"""
Driver Updater for Windows
--------------------------
Scans for driver updates through the Windows Update Agent (the same source
Windows Update uses), shows them in a list, and installs ONLY the ones you tick.
Also lists every driver currently installed (name, version, date, provider).

Requirements:
    - Windows 10/11
    - Python 3.9+
    - pip install pywin32
    - Run as Administrator (the app offers to relaunch itself elevated)

Run:
    python driver_updater.py
"""

import sys
import os
import re
import traceback
import faulthandler
import json
import math
import glob
import bisect
import ctypes
import queue
import hashlib
import base64
import struct
import zlib
import io
import fnmatch
import zipfile
import shutil
import tempfile
import datetime
import threading
import time
import subprocess
import webbrowser
import urllib.request
import urllib.error
import urllib.parse
import typing
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkfont

if sys.platform != "win32":
    print("This tool only runs on Windows.")
    sys.exit(1)

try:
    import pythoncom
    import win32com.client
except ImportError:
    # Show a friendly message even when launched by double-click.
    try:
        ctypes.windll.user32.MessageBoxW(
            0,
            "The 'pywin32' package is missing.\n\nOpen Command Prompt and run:\n\n"
            "    pip install pywin32\n\nThen start this program again.",
            "Driver Updater",
            0x10,
        )
    except Exception:
        pass
    print("Missing dependency. Run:  pip install pywin32")
    sys.exit(1)

# The work behind the pages (no window): drivers, programs, clean-up, uninstalling,
# startup apps, history, settings, scheduled checks, app updates. See pdu_core.py.
from pdu_core import *  # noqa: E402,F401,F403
from pdu_core import (  # noqa: E402
    _powershell, _ps_quote, _shortcut_target,
)

# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------
CHECKED, UNCHECKED = "☑", "☐"
FONT = "Segoe UI"       # body text  -> Inter when available


# --------------------------------------------------------------------------
# Updating the app itself, from the newest release on GitHub. A release carries the built
# DriverUpdater.exe and DriverUpdater.exe.sha256 (make them with release.ps1). The app
# compares versions, downloads the new exe, checks it, and swaps it in while closed.
# --------------------------------------------------------------------------
UPDATE_REPO = "imsogene/ProDriverUpdater"
UPDATE_ASSET = "DriverUpdater.exe"
UPDATE_API = f"https://api.github.com/repos/{UPDATE_REPO}/releases/latest"
UPDATE_PAGE = f"https://github.com/{UPDATE_REPO}/releases"
UPDATE_DOWNLOAD_PREFIX = f"https://github.com/{UPDATE_REPO}/releases/download/"


class UpdateError(Exception):
    """A failed update step. kind: 'none' (nothing published / repo not public),
    'offline', 'busy' (GitHub rate limit), 'bad' (a broken or unexpected file), 'fail'."""

    def __init__(self, kind, message):
        super().__init__(message)
        self.kind = kind


def is_frozen_app():
    """True when running as the built DriverUpdater.exe (which can replace itself)."""
    return bool(getattr(sys, "frozen", False)) and sys.executable.lower().endswith(".exe")


def release_notes_lines(body, limit=4):
    """The first few lines of a release's notes as plain text (Markdown marks removed)."""
    out = []
    for line in (body or "").replace("\r", "").split("\n"):
        if line.lstrip().startswith("#"):                     # a heading, not a change
            continue
        line = re.sub(r"^\s*([-*+]|\d+[.)])\s*", "", line).strip()
        line = re.sub(r"[*_`]+", "", re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", line)).strip()
        if line:
            out.append(line if len(line) <= 110 else line[:107].rstrip() + "…")
        if len(out) >= limit:
            break
    return out


def fetch_latest_release(timeout=15):
    """The newest published release: dict(version, tag, name, notes, published (datetime or
    None), page, url, size, sha_url). Raises UpdateError."""
    req = urllib.request.Request(UPDATE_API, headers={
        "User-Agent": f"PRO-Driver-Updater/{APP_VERSION}", "Accept": "application/vnd.github+json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            rel = json.loads(r.read().decode("utf-8", "replace"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise UpdateError("none", "No releases are published on GitHub yet (or the repository "
                                      "is private).")
        if e.code in (403, 429):
            raise UpdateError("busy", "GitHub is limiting requests right now. Try again in a few minutes.")
        raise UpdateError("fail", f"GitHub answered with an error ({e.code}).")
    except (urllib.error.URLError, TimeoutError, OSError):
        raise UpdateError("offline", "Couldn't reach GitHub. Check your internet connection.")
    except ValueError:
        raise UpdateError("fail", "GitHub sent an answer that couldn't be read.")
    tag = str(rel.get("tag_name") or "")
    if not re.search(r"\d", tag):
        raise UpdateError("fail", f"The newest release has no version number in its tag ({tag or 'none'}).")
    assets = {str(a.get("name", "")).lower(): a for a in rel.get("assets") or []}
    exe = assets.get(UPDATE_ASSET.lower())
    sha = assets.get(UPDATE_ASSET.lower() + ".sha256")
    published = None
    try:
        published = datetime.datetime.strptime(str(rel.get("published_at")), "%Y-%m-%dT%H:%M:%SZ")
    except ValueError:
        pass
    return {"version": tag.lstrip("vV"), "tag": tag, "name": str(rel.get("name") or tag),
            "notes": release_notes_lines(rel.get("body")), "published": published,
            "page": str(rel.get("html_url") or UPDATE_PAGE),
            "url": str(exe.get("browser_download_url", "")) if exe else "",
            "size": int(exe.get("size") or 0) if exe else 0,
            "sha_url": str(sha.get("browser_download_url", "")) if sha else ""}


def is_newer(version, than=APP_VERSION):
    return vkey(version) > vkey(than)


def download_update(rel, progress, cancelled):
    """Download the release's exe to %TEMP% and check it (size, a Windows program, and the
    SHA-256 published with it). progress(done, total); cancelled() -> True stops it.
    Returns the file's path. Raises UpdateError."""
    url = rel.get("url") or ""
    if not url.startswith(UPDATE_DOWNLOAD_PREFIX) or not url.lower().endswith(".exe"):
        raise UpdateError("bad", f"The release has no {UPDATE_ASSET} to download.")
    folder = os.path.join(tempfile.gettempdir(), "ProDriverUpdater-update")
    os.makedirs(folder, exist_ok=True)
    dest = os.path.join(folder, f"DriverUpdater-{re.sub(r'[^0-9A-Za-z.]', '', rel['version'])}.exe")
    part = dest + ".part"
    digest, done = hashlib.sha256(), 0
    headers = {"User-Agent": f"PRO-Driver-Updater/{APP_VERSION}"}
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=60) as r, \
                open(part, "wb") as f:
            total = int(r.headers.get("Content-Length") or rel.get("size") or 0)
            while True:
                if cancelled():
                    raise UpdateError("cancel", "Download cancelled.")
                chunk = r.read(256 * 1024)
                if not chunk:
                    break
                if done == 0 and not chunk.startswith(b"MZ"):
                    raise UpdateError("bad", "The download isn't a Windows program, so it was not used.")
                f.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                progress(done, total)
        if rel.get("size") and done != rel["size"]:
            raise UpdateError("bad", "The download was incomplete. Please try again.")
        if rel.get("sha_url"):
            if not rel["sha_url"].startswith(UPDATE_DOWNLOAD_PREFIX):
                raise UpdateError("bad", "The release's checksum file is in an unexpected place.")
            with urllib.request.urlopen(urllib.request.Request(rel["sha_url"], headers=headers),
                                        timeout=30) as r:
                want = re.findall(r"[0-9a-fA-F]{64}", r.read(4096).decode("ascii", "replace"))
            if not want or want[0].lower() != digest.hexdigest():
                raise UpdateError("bad", "The download's checksum doesn't match the release, so it "
                                         "was deleted.")
        os.replace(part, dest)
        return dest
    except UpdateError:
        raise
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise UpdateError("offline", f"The download stopped ({e}).")
    finally:
        try:
            if os.path.exists(part):
                os.remove(part)
        except OSError:
            pass


def install_update(new_exe, wait_pid=None):
    """Start a small helper that waits for this app to close, swaps the new exe in (putting
    the old one back if anything fails) and starts it. The caller then closes the app.
    Only for the built exe (see is_frozen_app). wait_pid: the process to wait for (this
    one). Raises UpdateError."""
    wait_pid = int(wait_pid or os.getpid())
    target = sys.executable
    if not is_frozen_app():
        raise UpdateError("fail", "Updating replaces DriverUpdater.exe; this copy runs from source.")
    if not (os.path.isfile(new_exe) and os.access(os.path.dirname(target) or ".", os.W_OK)):
        raise UpdateError("fail", "Windows won't let the app replace its own file in this folder.")
    helper = os.path.join(os.path.dirname(new_exe), "install-update.cmd")
    # 1. Wait until the app's process has exited (up to two minutes). Windows lets a running
    #    exe be renamed, so without this the new version could start beside the old one.
    # 2. Move the old exe aside, retrying while it is still in use (up to a minute), copy the
    #    new one in (or put the old one back if that fails), and start it.
    # 3. Delete the old copy once Windows lets go of it, then the helper itself.
    # 'ping' stands in for 'timeout', which fails without a console window.
    script = "\r\n".join([
        "@echo off", "setlocal",
        f'set "TARGET={target}"', f'set "NEW={new_exe}"', 'set "OLD=%TARGET%.old"',
        f'set "PID={wait_pid}"', "set /a W=0", "set /a TRIES=0", "set /a C=0",
        ":waitpid", "set /a W+=1",
        "if %W% GTR 120 goto move",
        'tasklist /FI "PID eq %PID%" /NH 2>nul | find " %PID% " >nul',
        "if errorlevel 1 goto move",
        "ping -n 2 127.0.0.1 >nul", "goto waitpid",
        ":move", "set /a TRIES+=1",
        'if exist "%OLD%" del /f /q "%OLD%" >nul 2>nul',
        'move /y "%TARGET%" "%OLD%" >nul 2>nul',
        "if not errorlevel 1 goto swap",
        "if %TRIES% GEQ 60 goto start",
        "ping -n 2 127.0.0.1 >nul", "goto move",
        ":swap",
        'copy /y "%NEW%" "%TARGET%" >nul 2>nul',
        'if errorlevel 1 (move /y "%OLD%" "%TARGET%" >nul 2>nul & goto start)',
        'del /f /q "%NEW%" >nul 2>nul',
        ":start",
        'start "" "%TARGET%"',
        ":cleanup", "set /a C+=1",
        'del /f /q "%OLD%" >nul 2>nul',
        'if not exist "%OLD%" goto end',
        "if %C% GEQ 30 goto end",
        "ping -n 2 127.0.0.1 >nul", "goto cleanup",
        ":end",
        '(goto) 2>nul & del "%~f0"', ""])
    try:
        with open(helper, "w", encoding="oem", newline="") as f:
            f.write(script)
    except (UnicodeEncodeError, LookupError):
        raise UpdateError("fail", "The app's folder name has characters the installer can't use.")
    except OSError as e:
        raise UpdateError("fail", f"Couldn't prepare the installer ({e}).")
    try:
        subprocess.Popen(["cmd.exe", "/c", helper], creationflags=CREATE_NO_WINDOW | 0x00000200,  # new group
                         close_fds=True, cwd=os.path.dirname(new_exe))
    except OSError as e:
        raise UpdateError("fail", f"Couldn't start the installer ({e}).")
HEAD = "Segoe UI"       # headings, menu, buttons -> Inter when available


def load_embedded_fonts():
    """Write the embedded TTFs to a temp folder and register them for this process only
    (Windows FR_PRIVATE). Returns how many were loaded; 0 elsewhere or on any problem."""
    if sys.platform != "win32":
        return 0
    n = 0
    try:
        import base64
        folder = os.path.join(tempfile.gettempdir(), "ProDriverUpdater_fonts")
        os.makedirs(folder, exist_ok=True)
        add = ctypes.windll.gdi32.AddFontResourceExW
        add.argtypes = [ctypes.c_wchar_p, ctypes.c_uint, ctypes.c_void_p]
        for name, data in FONT_DATA.items():
            path = os.path.join(folder, name)
            raw = base64.b64decode(data)
            if not (os.path.exists(path) and os.path.getsize(path) == len(raw)):
                with open(path, "wb") as fh:
                    fh.write(raw)
            n += 1 if add(path, 0x10, None) else 0
    except Exception:
        pass
    return n


def setup_fonts(root):
    """Pick Inter if Tk can see it, otherwise keep Segoe UI."""
    global FONT, HEAD
    try:
        have = {f.lower() for f in tkfont.families(root)}
    except Exception:
        have = set()
    if "inter" in have:
        FONT = HEAD = "Inter"


# Dark card-dashboard look (mockups/app-redesign.html): a near-black page, cards a shade
# lighter with hairline borders, purple accents, orange as the second chart colour.
# side = the sidebar (side2: the colour at its bottom, the same now; they differed when it
# was a gradient), side_fg = its unselected names and icons, side_hi = the open page's.
# The design before this one is kept at the git tag `classic-design`.
PALETTES = {
    "dark": dict(
        bg="#08080e", surface="#111019", surface2="#1b1a27", border="#242331",
        text="#f5f4fb", muted="#8c889f", accent="#8b5cf6", accent_hover="#a07dff",
        accent_text="#ffffff", good="#34d399", warn="#f5b942", bad="#fb7185",
        select="#231c44", stripe="#0d0d15", checked="#1f1940", sidebar="#0b0b13",
        side="#0b0b13", side2="#0b0b13", side_fg="#8c889f", side_hi="#b9a3ff", orange="#ff7b4a"),
    "light": dict(
        bg="#f4f3f9", surface="#ffffff", surface2="#efedf6", border="#e4e1ef",
        text="#1c1530", muted="#6d6888", accent="#6d28d9", accent_hover="#7c3aed",
        accent_text="#ffffff", good="#13885a", warn="#b7791f", bad="#d92d20",
        select="#ede7fe", stripe="#f8f7fc", checked="#efe8ff", sidebar="#fbfaff",
        side="#fbfaff", side2="#fbfaff", side_fg="#6d6888", side_hi="#6d28d9", orange="#ff7a45"),
}
assert set(PALETTES) == set(THEME_NAMES), "pdu_core.THEME_NAMES must list PALETTES' themes"


def enable_dpi_awareness():
    """Make the window crisp on high-DPI screens instead of blurry-scaled."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def make_borderless(win):
    """Remove the Windows title bar (keeps the resize edges, taskbar button and minimise).
    Returns True when Windows accepted it."""
    try:
        win.update_idletasks()
        user32 = ctypes.windll.user32
        hwnd = user32.GetParent(win.winfo_id())
        style = user32.GetWindowLongW(hwnd, -16)
        style &= ~0x00C00000                                  # WS_CAPTION
        style |= 0x00040000 | 0x00020000 | 0x00010000         # THICKFRAME, MINIMIZEBOX, MAXIMIZEBOX
        user32.SetWindowLongW(hwnd, -16, style)
        user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x37)         # re-apply the frame
        return True
    except Exception:
        return False


def set_titlebar_dark(win, dark):
    """Dark/light title bar on Windows 10 (2004+) and 11. Silently ignored elsewhere."""
    try:
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
        value = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(value), ctypes.sizeof(value)) == 0:
                break
    except Exception:
        pass


def glass_supported():
    """Acrylic blur-behind needs Windows 10 1809 (build 17763) or newer."""
    try:
        return sys.platform == "win32" and sys.getwindowsversion().build >= 17763
    except Exception:
        return False


def blur_alpha(strength):
    """Blur 1..100 -> tint opacity (higher blur = more see-through, never below the floor)."""
    t = max(0, min(100, strength)) / 100.0
    return int(round(BLUR_MAX_ALPHA - t * (BLUR_MAX_ALPHA - BLUR_MIN_ALPHA)))


class _ACCENT_POLICY(ctypes.Structure):
    _fields_ = [("AccentState", ctypes.c_int), ("AccentFlags", ctypes.c_int),
                ("GradientColor", ctypes.c_uint), ("AnimationId", ctypes.c_int)]


class _WCA_DATA(ctypes.Structure):
    _fields_ = [("Attribute", ctypes.c_int), ("Data", ctypes.c_void_p),
                ("SizeOfData", ctypes.c_size_t)]


def set_window_blur(win, enabled, tint_hex, alpha):
    """Turn the acrylic (frosted glass) backdrop on/off. True if Windows accepted it."""
    try:
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
        r, g, b = (int(tint_hex[i:i + 2], 16) for i in (1, 3, 5))
        accent = _ACCENT_POLICY(4 if enabled else 0, 0,
                                r | (g << 8) | (b << 16) | (max(1, alpha) << 24), 0)
        data = _WCA_DATA(0x13, ctypes.cast(ctypes.byref(accent), ctypes.c_void_p),
                         ctypes.sizeof(accent))
        fn = ctypes.windll.user32.SetWindowCompositionAttribute
        fn.argtypes = [ctypes.c_void_p, ctypes.POINTER(_WCA_DATA)]
        fn.restype = ctypes.c_int
        return bool(fn(hwnd, ctypes.byref(data)))
    except Exception:
        return False


def blend(c1, c2, t):
    """Mix two #rrggbb colours (t=0 gives c1, t=1 gives c2)."""
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


# --------------------------------------------------------------------------
# Anti-aliased drawing. Tk's canvas draws every shape with hard, stair-stepped edges, so
# the welcome cards' art (their banners, round badges and icons) is painted with GDI+,
# which is built into Windows, into an image that sits on the canvas. Text stays on the
# canvas. Shapes are recorded first and only painted when they differ from the last
# frame, so a card that isn't moving costs nothing.
# --------------------------------------------------------------------------

class _GpPointF(ctypes.Structure):
    _fields_ = [("X", ctypes.c_float), ("Y", ctypes.c_float)]


class _GpStartupInput(ctypes.Structure):
    _fields_ = [("GdiplusVersion", ctypes.c_uint32), ("DebugEventCallback", ctypes.c_void_p),
                ("SuppressBackgroundThread", ctypes.c_int), ("SuppressExternalCodecs", ctypes.c_int)]


class _Gdip:
    """The few GDI+ flat-API calls the painter needs (loaded on first use)."""
    _api = None

    @classmethod
    def api(cls):
        if cls._api is None:
            cls._api = cls()
        return cls._api

    def __init__(self):
        dll = ctypes.WinDLL("gdiplus")
        VP, F, I = ctypes.c_void_p, ctypes.c_float, ctypes.c_int
        PVP, PPT = ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(_GpPointF)
        U = ctypes.c_uint32
        sigs = {
            "GdiplusStartup": (ctypes.POINTER(ctypes.c_size_t), ctypes.POINTER(_GpStartupInput), VP),
            "GdipCreateBitmapFromScan0": (I, I, I, I, VP, PVP),
            "GdipGetImageGraphicsContext": (VP, PVP),
            "GdipSetSmoothingMode": (VP, I),
            "GdipSetPixelOffsetMode": (VP, I),
            "GdipTranslateWorldTransform": (VP, F, F, I),
            "GdipDeleteGraphics": (VP,),
            "GdipDisposeImage": (VP,),
            "GdipCreateSolidFill": (U, PVP),
            "GdipCreateLineBrush": (PPT, PPT, U, U, I, PVP),
            "GdipCreatePathGradientFromPath": (VP, PVP),
            "GdipSetPathGradientCenterColor": (VP, U),
            "GdipSetPathGradientSurroundColorsWithCount": (VP, ctypes.POINTER(U), ctypes.POINTER(I)),
            "GdipSetPathGradientCenterPoint": (VP, PPT),
            "GdipSetPathGradientFocusScales": (VP, F, F),
            "GdipDeleteBrush": (VP,),
            "GdipCreatePen1": (U, F, I, PVP),
            "GdipSetPenLineCap197819": (VP, I, I, I),
            "GdipSetPenLineJoin": (VP, I),
            "GdipDeletePen": (VP,),
            "GdipCreatePath": (I, PVP),
            "GdipDeletePath": (VP,),
            "GdipAddPathBezier": (VP, F, F, F, F, F, F, F, F),
            "GdipAddPathLine": (VP, F, F, F, F),
            "GdipAddPathLine2": (VP, PPT, I),
            "GdipAddPathEllipse": (VP, F, F, F, F),
            "GdipAddPathArc": (VP, F, F, F, F, F, F),
            "GdipAddPathPie": (VP, F, F, F, F, F, F),
            "GdipClosePathFigure": (VP,),
            "GdipDrawImageRectI": (VP, VP, I, I, I, I),
            "GdipSetInterpolationMode": (VP, I),
            "GdipSetCompositingMode": (VP, I),
            "GdipFillPath": (VP, VP, VP),
            "GdipDrawPath": (VP, VP, VP),
            # pictures (AAPainter.sprite): drawn turned/stretched, greyed through a colour matrix
            "GdipSaveGraphics": (VP, ctypes.POINTER(U)),
            "GdipRestoreGraphics": (VP, U),
            "GdipRotateWorldTransform": (VP, F, I),
            "GdipScaleWorldTransform": (VP, F, F, I),
            "GdipDrawImageRectRect": (VP, VP, F, F, F, F, F, F, F, F, I, VP, VP, VP),
            "GdipCreateImageAttributes": (PVP,),
            "GdipSetImageAttributesColorMatrix": (VP, I, I, VP, VP, I),
            "GdipDisposeImageAttributes": (VP,),
        }
        for name, args in sigs.items():
            f = getattr(dll, name)
            f.argtypes, f.restype = list(args), ctypes.c_int
            setattr(self, name if name == "GdiplusStartup" else name[4:], f)   # GdipFillPath -> FillPath
        token = ctypes.c_size_t()
        if self.GdiplusStartup(ctypes.byref(token), ctypes.byref(_GpStartupInput(1, None, 0, 0)), None) != 0:
            raise OSError("GDI+ did not start")
        self.token = token                         # kept for the life of the program

    def __getattr__(self, name: str) -> "typing.Any":   # the calls above, set at run time
        raise AttributeError(name)


def _argb(colour, alpha=1.0):
    """'#rrggbb' (+ opacity 0..1) as a GDI+ colour, with red and blue swapped: GDI+ stores
    24-bit pixels blue first, so this way its pixels come out in the red-first order a PPM
    image needs, with nothing to reorder afterwards (blending treats each channel alike)."""
    a = max(0, min(255, int(round(alpha * 255))))
    return (a << 24) | int(colour[5:7] + colour[3:5] + colour[1:3], 16)


class AAPainter:
    """Records shapes (in canvas coordinates) and paints them anti-aliased into a PNG.
    Colours are '#rrggbb'; `alpha` makes a shape see-through (shadows)."""

    def __init__(self):
        self.ops = []

    @classmethod
    def joined(cls, *painters):
        """One painter with the shapes of several, in order."""
        p = cls()
        for q in painters:
            p.ops.extend(q.ops)
        return p

    # ---- recording --------------------------------------------------------------------------
    def rrect(self, x0, y0, x1, y1, r, fill=None, outline=None, width=1.0, alpha=1.0, hole=None):
        """A rounded rectangle with the same corners as round_rect(). hole=(x0, y0, x1, y1, r):
        leave that rounded rectangle out (a shadow ring round a card, which is much cheaper
        to paint than the shadow's whole area)."""
        self.ops.append(("rrect", x0, y0, x1, y1, r, fill, outline, width, alpha, hole))

    def vgrad(self, x0, y0, x1, y1, r, top, bot, vee=None):
        """A rounded rectangle filled top-to-bottom from `top` to `bot`. vee=(yv, yb, mx):
        its bottom is a V instead (the sides end at yv, the point is at (mx, yb))."""
        self.ops.append(("vgrad", x0, y0, x1, y1, r, top, bot, vee))

    def oval(self, x0, y0, x1, y1, fill=None, outline=None, width=1.0, alpha=1.0, hole=None, smooth=True):
        """An ellipse; hole=(x0, y0, x1, y1): leave that ellipse out (a ring). smooth=False:
        hard edges, much quicker; for edges between colours too alike for any step to show
        (the steps of a soft glow)."""
        self.ops.append(("oval", x0, y0, x1, y1, fill, outline, width, alpha, hole, smooth))

    def radial(self, cx, cy, r, outer, inner, fx, fy, core):
        """A disc shading from `outer` at its rim to `inner` round (fx, fy); the middle
        `core` share of it is solid `inner` (a lit ball)."""
        self.ops.append(("radial", cx, cy, r, outer, inner, fx, fy, core))

    def rrect_radial(self, x0, y0, x1, y1, r, outer, inner, fx, fy, core):
        """radial() for a rounded rectangle (round_rect's corners): a lit tile."""
        self.ops.append(("rradial", x0, y0, x1, y1, r, outer, inner, fx, fy, core))

    def ball(self, cx, cy, r, outer, inner, fx, fy, core):
        """radial() for a disc that is painted again and again with the same look (an
        animated orb): its picture is made once and then just stamped, which is far quicker
        than shading it afresh every frame. Sizes and offsets are rounded to 1/4 pixel."""
        q = lambda v: round(v * 4) / 4                                 # noqa: E731
        self.ops.append(("ball", q(cx), q(cy), q(r), outer, inner, q(fx - cx), q(fy - cy), core))

    _balls = {}                                                        # look -> (bitmap, buffer, w, h)

    @classmethod
    def _ball_bitmap(cls, gp, cx, cy, r, outer, inner, dfx, dfy, core):
        """A see-through bitmap of the shaded disc, its top-left at whole pixel (ix, iy)."""
        ix, iy = int(math.floor(cx - r)) - 1, int(math.floor(cy - r)) - 1
        key = (cx - ix, cy - iy, r, outer, inner, dfx, dfy, core)      # the look, wherever it is
        hit = cls._balls.get(key)
        if hit is None:
            if len(cls._balls) >= 12:                                  # a few sizes while it breathes
                for bmp, _buf, _w, _h in cls._balls.values():
                    gp.DisposeImage(bmp)
                cls._balls.clear()
            w = h = int(math.ceil(2 * r)) + 3
            buf = (ctypes.c_ubyte * (w * h * 4))()                     # transparent
            bmp, g = ctypes.c_void_p(), ctypes.c_void_p()
            gp.CreateBitmapFromScan0(w, h, w * 4, 0x000E200B, buf, ctypes.byref(bmp))   # premultiplied ARGB
            gp.GetImageGraphicsContext(bmp, ctypes.byref(g))
            gp.SetSmoothingMode(g, 4)
            gp.SetPixelOffsetMode(g, 4)
            lx, ly = key[0], key[1]
            AAPainter()._paint(gp, g, ("radial", lx, ly, r, outer, inner, lx + dfx, ly + dfy, core))
            gp.DeleteGraphics(g)
            hit = cls._balls[key] = (bmp, buf, w, h)
        return hit, ix, iy

    def arc(self, x0, y0, x1, y1, start, extent, colour, width, cap="round"):
        """Like create_arc(style='arc'): degrees, anticlockwise from 3 o'clock."""
        self.ops.append(("arc", x0, y0, x1, y1, start, extent, colour, width, cap))

    def pie(self, x0, y0, x1, y1, start, extent, fill=None, outline=None, width=1.0, chord=False):
        """Like create_arc(style='pieslice' or 'chord')."""
        self.ops.append(("pie", x0, y0, x1, y1, start, extent, fill, outline, width, chord))

    def line(self, pts, colour, width, round_ends=True, cap=None):
        """A polyline with round joins. cap: 'round', 'butt' or 'projecting' (else round_ends)."""
        self.ops.append(("line", tuple(pts), colour, width, cap or ("round" if round_ends else "butt")))

    def poly(self, pts, fill=None, outline=None, width=1.0, smooth=False):
        """A filled polygon; smooth=True rounds it like create_polygon(smooth=True)."""
        self.ops.append(("poly", tuple(pts), fill, outline, width, smooth))

    def sprite(self, key, x0, y0, size, pivot=(0.5, 0.5), angle=0.0, sx=1.0, sy=1.0, grey=0.0, fade=1.0, bg=None):
        """A picture from sprite_bitmap(key), drawn in the square (x0, y0, size). It is
        turned `angle` degrees (anticlockwise, like arc()) and stretched sx, sy round its
        `pivot` (fractions of the square). grey (0..1): drained of colour and pulled towards
        `bg`, the way the cards grey their shapes; fade (0..1): see-through."""
        self.ops.append(("sprite", key, x0, y0, size, pivot, angle, sx, sy, grey, fade, bg))

    _sprites = {}                                                      # key -> [levels] or None

    @staticmethod
    def _half(gp, src, w, h):
        """A copy of bitmap src at half the size (high-quality), as (bitmap, buffer, w, h)."""
        hw, hh = max(1, w // 2), max(1, h // 2)
        buf = (ctypes.c_ubyte * (hw * hh * 4))()
        bmp, g = ctypes.c_void_p(), ctypes.c_void_p()
        if gp.CreateBitmapFromScan0(hw, hh, hw * 4, 0x000E200B, buf, ctypes.byref(bmp)) != 0:
            return None
        gp.GetImageGraphicsContext(bmp, ctypes.byref(g))
        gp.SetInterpolationMode(g, 7)                                  # high-quality bicubic
        gp.SetPixelOffsetMode(g, 4)
        gp.DrawImageRectRect(g, src, 0, 0, hw, hh, 0, 0, w, h, 2, None, None, None)
        gp.DeleteGraphics(g)
        return bmp, buf, hw, hh

    @classmethod
    def sprite_bitmap(cls, gp, key):
        """The GDI+ bitmaps of a PNG named by key (see sprite_png), decoded once: the picture
        and copies of it halved again and again (down to about 48 px), so it is only ever
        shrunk by up to half when drawn, which keeps fine lines sharp. None if it can't be
        had. Pixels are premultiplied and stored red first, like the PPM being painted (see
        _argb), so nothing gets swapped on the way."""
        if key in cls._sprites:
            return cls._sprites[key]
        hit: "list | None" = None
        try:
            dec = png_rgba_decode(base64.b64decode(sprite_png(key)))
            if dec:
                w, h, px = dec
                pre = bytearray(px)
                for i in range(3, len(pre), 4):
                    a = pre[i]
                    if a < 255:
                        pre[i - 3] = pre[i - 3] * a // 255
                        pre[i - 2] = pre[i - 2] * a // 255
                        pre[i - 1] = pre[i - 1] * a // 255
                buf = (ctypes.c_ubyte * len(pre)).from_buffer(pre)
                bmp = ctypes.c_void_p()
                if gp.CreateBitmapFromScan0(w, h, w * 4, 0x000E200B, buf, ctypes.byref(bmp)) == 0:
                    hit = [(bmp, (buf, pre), w, h)]
                    while hit[-1][2] > 96:
                        half = cls._half(gp, hit[-1][0], hit[-1][2], hit[-1][3])
                        if half is None:
                            break
                        hit.append(half)
        except Exception:
            hit = None
        cls._sprites[key] = hit
        return hit

    @staticmethod
    def _grey_matrix(grey, fade, bg):
        """GDI+ colour matrix: drain colour by 0.8*grey, pull 0.4*grey towards bg, alpha * fade.
        (Channels are in the swapped order the painter uses, so red's weight goes on blue.)"""
        k = 0.8 * grey
        wts = (0.11, 0.59, 0.30)                                       # luminance, swapped order
        t = 0.4 * grey if bg else 0.0
        tint = (int(bg[5:7], 16), int(bg[3:5], 16), int(bg[1:3], 16)) if bg else (0, 0, 0)
        m = [[0.0] * 5 for _ in range(5)]
        for j in range(3):
            for i in range(3):
                m[i][j] = ((1 - k) * (1.0 if i == j else 0.0) + k * wts[i]) * (1 - t)
            m[4][j] = t * tint[j] / 255.0
        m[3][3] = fade
        m[4][4] = 1.0
        return (ctypes.c_float * 25)(*[v for row in m for v in row])

    # ---- painting ---------------------------------------------------------------------------
    @staticmethod
    def _spline(gp, path, pts):
        """Tk's closed smooth curve: a quadratic Bezier through the middle of every edge,
        pulled towards each corner point (added as cubics, which is exact)."""
        P = [(pts[i], pts[i + 1]) for i in range(0, len(pts), 2)]
        n = len(P)
        for i in range(n):
            (ax, ay), (cx, cy), (bx, by) = P[i - 1], P[i], P[(i + 1) % n]
            sx, sy, ex, ey = (ax + cx) / 2, (ay + cy) / 2, (cx + bx) / 2, (cy + by) / 2
            gp.AddPathBezier(path, sx, sy, sx + (cx - sx) * 2 / 3, sy + (cy - sy) * 2 / 3,
                             ex + (cx - ex) * 2 / 3, ey + (cy - ey) * 2 / 3, ex, ey)
        gp.ClosePathFigure(path)

    @classmethod
    def _rrect_path(cls, gp, path, x0, y0, x1, y1, r, vee=None):
        r = max(0.0, min(r, (x1 - x0) / 2, (y1 - y0) / 2))
        if vee is None:
            cls._spline(gp, path, [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1,
                                   x1 - r, y1, x0 + r, y1, x0, y1, x0, y1 - r, x0, y0 + r, x0, y0])
            return
        yv, yb, mx = vee
        q = r / 2                                  # round_rect's corners are this deep
        k = 2 / 3
        gp.AddPathBezier(path, x0, y0 + q, x0, y0 + q - q * k, x0 + q - q * k, y0, x0 + q, y0)
        gp.AddPathLine(path, x0 + q, y0, x1 - q, y0)
        gp.AddPathBezier(path, x1 - q, y0, x1 - q + q * k, y0, x1, y0 + q - q * k, x1, y0 + q)
        pts = (_GpPointF * 4)(_GpPointF(x1, y0 + q), _GpPointF(x1, yv), _GpPointF(mx, yb), _GpPointF(x0, yv))
        gp.AddPathLine2(path, pts, 4)
        gp.ClosePathFigure(path)

    def render(self, w, h, ox, oy, bg):
        """The recorded shapes over a solid `bg`, as PPM bytes for a Tk PhotoImage; the
        image's top-left is canvas point (ox, oy). (PPM rather than PNG with see-through
        pixels: Tk reads it about four times faster, which keeps the animations smooth.)"""
        gp = _Gdip.api()
        # The PPM file is built in place: its header, then the pixels, which GDI+ paints
        # straight into it (in red-first order, see _argb), starting from a solid `bg`.
        head = b"P6\n%d %d\n255\n" % (w, h)
        buf = (ctypes.c_ubyte * (len(head) + w * h * 3)).from_buffer_copy(head + bytes.fromhex(bg[1:7]) * (w * h))
        bmp, g = ctypes.c_void_p(), ctypes.c_void_p()
        # 24bpp: opaque, so nothing to strip, and the least to copy. Its rows must be a
        # multiple of 4 bytes, which AAImage ensures (w is a multiple of 4).
        gp.CreateBitmapFromScan0(w, h, w * 3, 0x00021808, ctypes.addressof(buf) + len(head), ctypes.byref(bmp))
        try:
            gp.GetImageGraphicsContext(bmp, ctypes.byref(g))
            gp.SetSmoothingMode(g, 4)                                  # anti-aliased
            gp.SetPixelOffsetMode(g, 4)                                # pixel centres at +0.5, as in Tk
            gp.TranslateWorldTransform(g, -ox, -oy, 0)
            for op in self.ops:
                self._paint(gp, g, op)
        finally:
            if g:
                gp.DeleteGraphics(g)
            if bmp:
                gp.DisposeImage(bmp)
        return bytes(buf)

    @staticmethod
    def _brush(gp, colour, alpha=1.0):
        b = ctypes.c_void_p()
        gp.CreateSolidFill(_argb(colour, alpha), ctypes.byref(b))
        return b

    _CAPS = {"butt": 0, "projecting": 1, "round": 2}                   # GDI+ LineCap: flat, square, round

    @classmethod
    def _pen(cls, gp, colour, width, round_ends=True, alpha=1.0, cap=None):
        p = ctypes.c_void_p()
        gp.CreatePen1(_argb(colour, alpha), max(0.5, float(width)), 0, ctypes.byref(p))
        k = cls._CAPS.get(cap or ("round" if round_ends else "butt"), 2)
        if k:
            gp.SetPenLineCap197819(p, k, k, k)
        gp.SetPenLineJoin(p, 2)                                        # round joins
        return p

    def bounds(self):
        """(x0, y0, x1, y1) that every recorded shape fits in (with room for strokes and
        anti-aliasing), or None when nothing is recorded."""
        xs, ys = [], []
        for op in self.ops:
            kind = op[0]
            if kind in ("line", "poly"):
                pts, pad = op[1], (op[3] if kind == "line" else op[4]) / 2 + 2
                xs += [min(pts[0::2]) - pad, max(pts[0::2]) + pad]
                ys += [min(pts[1::2]) - pad, max(pts[1::2]) + pad]
            elif kind in ("radial", "ball"):
                _, cx, cy, r = op[:4]
                xs += [cx - r - 2, cx + r + 2]
                ys += [cy - r - 2, cy + r + 2]
            elif kind == "rradial":
                xs += [op[1] - 2, op[3] + 2]
                ys += [op[2] - 2, op[4] + 2]
            elif kind == "sprite":                                     # turned/stretched: be generous
                _, _k, x0, y0, size, _pv, _a, sx, sy = op[:9]
                grow = size * (max(1.0, sx, sy) * 0.5 + 0.25)
                xs += [x0 + size / 2 - grow, x0 + size / 2 + grow]
                ys += [y0 + size / 2 - grow, y0 + size / 2 + grow]
            else:                                                      # box first, then a stroke width
                at = {"rrect": 8, "oval": 7, "arc": 8, "pie": 9}.get(kind)    # where its stroke width is
                pad = 2 + (op[at] / 2 if at else 0)
                xs += [min(op[1], op[3]) - pad, max(op[1], op[3]) + pad]
                ys += [min(op[2], op[4]) - pad, max(op[2], op[4]) + pad]
        return (min(xs), min(ys), max(xs), max(ys)) if xs else None

    def _fill_stroke(self, gp, g, path, fill, outline, width, alpha=1.0):
        if fill:
            b = self._brush(gp, fill, alpha)
            gp.FillPath(g, b, path)
            gp.DeleteBrush(b)
        if outline:
            p = self._pen(gp, outline, width, alpha=alpha)
            gp.DrawPath(g, p, path)
            gp.DeletePen(p)

    def _paint(self, gp, g, op):
        kind = op[0]
        path = ctypes.c_void_p()
        gp.CreatePath(0, ctypes.byref(path))
        try:
            if kind == "rrect":
                _, x0, y0, x1, y1, r, fill, outline, width, alpha, hole = op
                self._rrect_path(gp, path, x0, y0, x1, y1, r)
                if hole:                                               # even-odd fill: a ring
                    self._rrect_path(gp, path, *hole)
                self._fill_stroke(gp, g, path, fill, outline, width, alpha)
            elif kind == "vgrad":
                _, x0, y0, x1, y1, r, top, bot, vee = op
                self._rrect_path(gp, path, x0, y0, x1, y1, r, vee)
                yend = vee[1] if vee else y1
                b = ctypes.c_void_p()
                gp.CreateLineBrush(ctypes.byref(_GpPointF(x0, y0 - 0.5)), ctypes.byref(_GpPointF(x0, yend + 0.5)),
                                   _argb(top), _argb(bot), 3, ctypes.byref(b))
                gp.FillPath(g, b, path)
                gp.DeleteBrush(b)
            elif kind == "oval":
                _, x0, y0, x1, y1, fill, outline, width, alpha, hole, smooth = op
                gp.AddPathEllipse(path, x0, y0, x1 - x0, y1 - y0)
                if hole:                                               # even-odd fill: a ring
                    gp.AddPathEllipse(path, hole[0], hole[1], hole[2] - hole[0], hole[3] - hole[1])
                if not smooth:
                    gp.SetSmoothingMode(g, 3)                          # none
                self._fill_stroke(gp, g, path, fill, outline, width, alpha)
                if not smooth:
                    gp.SetSmoothingMode(g, 4)
            elif kind == "ball":
                (bmp, _buf, w, h), ix, iy = self._ball_bitmap(gp, *op[1:])
                gp.SetInterpolationMode(g, 5)                          # nearest: a 1:1 copy, no blur
                gp.DrawImageRectI(g, bmp, ix, iy, w, h)
                gp.SetInterpolationMode(g, 0)
            elif kind == "sprite":
                _, key, x0, y0, size, (pvx, pvy), angle, sx, sy, grey, fade, bg = op
                hit = self.sprite_bitmap(gp, key)
                if hit is None or fade <= 0.0:
                    return
                need = size * max(1.0, sx, sy)                 # the smallest copy at least this big
                bmp, _keep, w, h = next((lv for lv in reversed(hit) if lv[2] >= need), hit[0])
                state = ctypes.c_uint32()
                gp.SaveGraphics(g, ctypes.byref(state))
                attrs = ctypes.c_void_p()
                try:
                    px_, py_ = x0 + pvx * size, y0 + pvy * size
                    # Prepended, so a point is moved to the pivot, stretched, turned, moved back.
                    gp.TranslateWorldTransform(g, px_, py_, 0)
                    if angle:
                        gp.RotateWorldTransform(g, -angle, 0)           # GDI+ turns clockwise
                    if sx != 1.0 or sy != 1.0:
                        gp.ScaleWorldTransform(g, sx, sy, 0)
                    gp.TranslateWorldTransform(g, -px_, -py_, 0)
                    gp.SetInterpolationMode(g, 7)                      # high-quality bicubic
                    if grey > 0.003 or fade < 0.999:
                        gp.CreateImageAttributes(ctypes.byref(attrs))
                        gp.SetImageAttributesColorMatrix(attrs, 0, 1, self._grey_matrix(grey, fade, bg), None, 0)
                    gp.DrawImageRectRect(g, bmp, x0, y0, size, size, 0, 0, w, h, 2, attrs, None, None)
                finally:
                    if attrs:
                        gp.DisposeImageAttributes(attrs)
                    gp.RestoreGraphics(g, state)
                    gp.SetInterpolationMode(g, 0)
            elif kind in ("radial", "rradial"):
                if kind == "radial":
                    _, cx, cy, r, outer, inner, fx, fy, core = op
                    gp.AddPathEllipse(path, cx - r, cy - r, 2 * r, 2 * r)
                else:
                    _, x0, y0, x1, y1, r, outer, inner, fx, fy, core = op
                    self._rrect_path(gp, path, x0, y0, x1, y1, r)
                b = self._brush(gp, outer)                             # a solid rim under the
                gp.FillPath(g, b, path)                                # gradient's own soft edge
                gp.DeleteBrush(b)
                b = ctypes.c_void_p()
                gp.CreatePathGradientFromPath(path, ctypes.byref(b))
                gp.SetPathGradientCenterColor(b, _argb(inner))
                cols, n = (ctypes.c_uint32 * 1)(_argb(outer)), ctypes.c_int(1)
                gp.SetPathGradientSurroundColorsWithCount(b, cols, ctypes.byref(n))
                gp.SetPathGradientCenterPoint(b, ctypes.byref(_GpPointF(fx, fy)))
                gp.SetPathGradientFocusScales(b, core, core)
                gp.FillPath(g, b, path)
                gp.DeleteBrush(b)
            elif kind == "arc":
                _, x0, y0, x1, y1, start, extent, colour, width, cap = op
                gp.AddPathArc(path, x0, y0, x1 - x0, y1 - y0, -start, -extent)   # GDI+ turns clockwise
                p = self._pen(gp, colour, width, cap=cap)
                gp.DrawPath(g, p, path)
                gp.DeletePen(p)
            elif kind == "pie":
                _, x0, y0, x1, y1, start, extent, fill, outline, width, chord = op
                if chord:
                    gp.AddPathArc(path, x0, y0, x1 - x0, y1 - y0, -start, -extent)
                    gp.ClosePathFigure(path)
                else:
                    gp.AddPathPie(path, x0, y0, x1 - x0, y1 - y0, -start, -extent)
                self._fill_stroke(gp, g, path, fill, outline, width)
            elif kind == "line":
                _, pts, colour, width, cap = op
                n = len(pts) // 2
                arr = (_GpPointF * n)(*[_GpPointF(pts[2 * k], pts[2 * k + 1]) for k in range(n)])
                gp.AddPathLine2(path, arr, n)
                p = self._pen(gp, colour, width, cap=cap)
                gp.DrawPath(g, p, path)
                gp.DeletePen(p)
            elif kind == "poly":
                _, pts, fill, outline, width, smooth = op
                if smooth:
                    self._spline(gp, path, list(pts))
                else:
                    n = len(pts) // 2
                    arr = (_GpPointF * n)(*[_GpPointF(pts[2 * k], pts[2 * k + 1]) for k in range(n)])
                    gp.AddPathLine2(path, arr, n)
                    gp.ClosePathFigure(path)
                self._fill_stroke(gp, g, path, fill, outline, width)
        finally:
            gp.DeletePath(path)


class AAImage:
    """One anti-aliased picture on a canvas: show() paints a painter's shapes into it,
    re-using the last image when nothing has changed."""

    def __init__(self, canvas):
        self.cv = canvas
        self.photo = None
        self.key = None

    @staticmethod
    def _key(painter, x0, y0, x1, y1, bg):
        ox, oy = int(math.floor(x0)), int(math.floor(y0))
        w, h = max(1, int(math.ceil(x1)) - ox), max(1, int(math.ceil(y1)) - oy)
        w = (w + 3) // 4 * 4                    # whole 4-byte pixel rows for GDI+ (see render)
        return (ox, oy, w, h, bg, painter.ops)

    def stale(self, painter, x0, y0, x1, y1, bg):
        """True if show() with these would have to paint the picture again."""
        return self.photo is None or self._key(painter, x0, y0, x1, y1, bg) != self.key

    def forget(self):
        """Paint it afresh next time it is shown."""
        self.key = None

    def show(self, painter, x0, y0, x1, y1, bg, extra=None, lower=True):
        """Paint the shapes within canvas box (x0, y0)-(x1, y1) over `bg`, beneath every
        other item on the canvas (so text drawn earlier or later stays on top), or with
        lower=False above everything drawn so far. `extra`: shapes painted on top only
        when the picture is painted afresh anyway."""
        key = self._key(painter, x0, y0, x1, y1, bg)
        ox, oy, w, h = key[:4]
        if key != self.key or self.photo is None:
            data = (AAPainter.joined(painter, extra) if extra else painter).render(w, h, ox, oy, bg)
            if self.photo is None:
                self.photo = tk.PhotoImage(master=self.cv, format="ppm", data=data)
            else:
                if (self.photo.width(), self.photo.height()) != (w, h):
                    self.photo.configure(width=w, height=h)
                # 'put' replaces the pixels in place: much quicker than configure(data=...)
                self.cv.tk.call(self.photo.name, "put", data, "-format", "ppm")
            self.key = key
        item = self.cv.create_image(ox, oy, image=self.photo, anchor="nw")
        if lower:
            self.cv.tag_lower(item)             # (a new item is already on top otherwise)
        return item



_TK_COLOURS = {}


def _hex_colour(widget, colour):
    """A Tk colour ('#rgb', '#rrggbb' or a name like 'white') as '#rrggbb'; None for ''."""
    if not colour:
        return None
    if colour[0] == "#" and len(colour) == 7:
        return colour.lower()
    hexed = _TK_COLOURS.get(colour)
    if hexed is None:
        r, g, b = widget.winfo_rgb(colour)
        hexed = _TK_COLOURS[colour] = "#%02x%02x%02x" % (r >> 8, g >> 8, b >> 8)
    return hexed


def _flat_coords(args):
    out = []
    for a in args:
        if isinstance(a, (list, tuple)):
            out.extend(_flat_coords(a))
        else:
            out.append(float(a))
    return out


class AALayer:
    """Anti-aliased drawing for a canvas's existing drawing code:

        with AALayer(canvas, image):
            ...code that calls canvas.create_oval / create_polygon / create_line /
               create_arc / create_rectangle (directly or through helpers like round_rect)...

    Inside the block those calls are recorded (with Tk's own defaults, e.g. an oval's black
    outline) and, at the end, painted smoothly into `image` (an AAImage) under every other
    item on the canvas. Text and images are untouched, so they stay crisp and on top.
    Options it can't reproduce (dashes, arrows, stipples, hidden items, smooth lines) fall
    back to the canvas's own item, so nothing is ever lost. Shapes give back item id 0, so
    code inside must not bind, move or measure them (hit areas are kept by hand instead)."""

    NAMES = ("create_oval", "create_rectangle", "create_polygon", "create_line", "create_arc")
    _UNSUPPORTED = ("dash", "arrow", "stipple", "outlinestipple", "dashoffset", "activefill",
                    "activeoutline", "activewidth")

    def __init__(self, canvas, image, bg=None, box=None, on_top=False):
        """on_top: put the picture above everything drawn so far (e.g. a tooltip box over
        earlier text), instead of under everything. Layers can be nested."""
        self.cv, self.img, self.bg, self.box, self.on_top = canvas, image, bg, box, on_top
        self.p = AAPainter()
        self._outer = {}

    def __enter__(self):
        d = self.cv.__dict__
        self._outer = {n: d[n] for n in self.NAMES if n in d}   # an enclosing layer's stand-ins
        for name in self.NAMES:
            setattr(self.cv, name, getattr(self, "_" + name))
        return self.p

    def __exit__(self, kind, _value, _tb):
        for name in self.NAMES:
            try:
                delattr(self.cv, name)          # the class's own methods again...
            except AttributeError:
                pass
        for name, fn in self._outer.items():   # ...or the enclosing layer's
            setattr(self.cv, name, fn)
        if kind is None:
            self.flush()
        return False

    def flush(self):
        b = self.box or self.p.bounds()
        if b is None:
            return
        cv = self.cv
        w = cv.winfo_width() if cv.winfo_width() > 1 else cv.winfo_reqwidth()
        h = cv.winfo_height() if cv.winfo_height() > 1 else cv.winfo_reqheight()
        vx, vy = cv.canvasx(0), cv.canvasy(0)    # the visible part, in canvas coordinates (scrolled)
        x0, y0, x1, y1 = max(vx, b[0]), max(vy, b[1]), min(vx + w, b[2]), min(vy + h, b[3])
        if x1 - x0 >= 1 and y1 - y0 >= 1:
            self.img.show(self.p, x0, y0, x1, y1, _hex_colour(cv, self.bg or cv.cget("bg")), lower=not self.on_top)

    # ---- stand-ins for the canvas's own calls -------------------------------------------------
    def _native(self, name, args, kw):
        return getattr(type(self.cv), name)(self.cv, *args, **kw)

    def _plain(self, name, args, kw):
        """True if these options can be painted here (else the canvas draws it itself).
        Tagged shapes stay real canvas items: code may bind clicks to them or move them."""
        if kw.get("state") == "hidden" or kw.get("tags") or kw.get("tag"):
            return False
        return not any(kw.get(k) for k in self._UNSUPPORTED)

    def _col(self, colour):
        return _hex_colour(self.cv, colour)

    def _create_oval(self, *args, **kw):
        if not self._plain("create_oval", args, kw):
            return self._native("create_oval", args, kw)
        x0, y0, x1, y1 = _flat_coords(args)[:4]
        self.p.oval(min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1), fill=self._col(kw.get("fill", "")),
                    outline=self._col(kw.get("outline", "black")), width=float(kw.get("width", 1)))
        return 0

    def _create_rectangle(self, *args, **kw):
        if not self._plain("create_rectangle", args, kw):
            return self._native("create_rectangle", args, kw)
        x0, y0, x1, y1 = _flat_coords(args)[:4]
        fill, outline = self._col(kw.get("fill", "")), self._col(kw.get("outline", "black"))
        width = float(kw.get("width", 1))
        if fill:                                # whole pixels, so its edges are crisp as in Tk
            self.p.poly((x0, y0, x1, y0, x1, y1, x0, y1), fill=fill)
        if outline:                             # an odd-width outline on whole pixels too
            o = 0.5 if int(round(width)) % 2 else 0.0
            self.p.poly((x0 + o, y0 + o, x1 - o, y0 + o, x1 - o, y1 - o, x0 + o, y1 - o),
                        outline=outline, width=width)
        return 0

    def _create_polygon(self, *args, **kw):
        if not self._plain("create_polygon", args, kw):
            return self._native("create_polygon", args, kw)
        pts = _flat_coords(args)
        if len(pts) >= 4 and pts[:2] == pts[-2:]:
            pts = pts[:-2]                      # Tk closes it anyway
        if len(pts) < 6:
            return 0
        self.p.poly(pts, fill=self._col(kw.get("fill", "black")), outline=self._col(kw.get("outline", "")),
                    width=float(kw.get("width", 1)), smooth=bool(kw.get("smooth", False)))
        return 0

    @staticmethod
    def _crisp(pts, width):
        """A straight (level or upright) line of odd width moved half a pixel, onto whole
        pixels as Tk draws it; otherwise anti-aliasing would smear a 1 px divider over two."""
        if int(round(width)) % 2 == 0:
            return pts
        xs, ys = pts[0::2], pts[1::2]
        if len(set(ys)) == 1:
            return [v + 0.5 if i % 2 else v for i, v in enumerate(pts)]
        if len(set(xs)) == 1:
            return [v + 0.5 if i % 2 == 0 else v for i, v in enumerate(pts)]
        return pts

    def _create_line(self, *args, **kw):
        if not self._plain("create_line", args, kw) or kw.get("smooth"):
            return self._native("create_line", args, kw)
        pts = _flat_coords(args)
        colour = self._col(kw.get("fill", "black"))
        width = float(kw.get("width", 1))
        if len(pts) >= 4 and colour:
            self.p.line(self._crisp(pts, width), colour, width, cap=kw.get("capstyle", "butt"))
        return 0

    def _create_arc(self, *args, **kw):
        if not self._plain("create_arc", args, kw):
            return self._native("create_arc", args, kw)
        x0, y0, x1, y1 = _flat_coords(args)[:4]
        box = (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))
        start, extent = float(kw.get("start", 0)), float(kw.get("extent", 90))
        style, width = kw.get("style", "pieslice"), float(kw.get("width", 1))
        outline = self._col(kw.get("outline", "black"))
        if style == "arc":
            if outline:
                self.p.arc(*box, start, extent, outline, width, cap="butt")
        else:
            self.p.pie(*box, start, extent, fill=self._col(kw.get("fill", "")), outline=outline,
                       width=width, chord=style == "chord")
        return 0


def aa_drawn(method):
    """Decorator for a canvas's drawing method: the shapes it draws are anti-aliased (see
    AALayer), in one picture per canvas. Inside another anti-aliased drawing of the same
    canvas it just runs (its shapes join that one)."""
    import functools

    @functools.wraps(method)
    def wrapper(self, *args, **kw):
        if "create_oval" in self.__dict__:      # already inside a layer on this canvas
            return method(self, *args, **kw)
        img = self.__dict__.get("_aa_image")
        if img is None:
            img = self._aa_image = AAImage(self)
        with AALayer(self, img) as p:
            self._aa_p = p                      # for shapes the canvas calls can't make (sprites)
            try:
                return method(self, *args, **kw)
            finally:
                self._aa_p = None
    return wrapper


def paint_capsule(img, thickness, fg, bg):
    """Draw an anti-aliased vertical pill (a scrollbar thumb) centred in a PhotoImage,
    over a solid background colour. Used for the 9-slice scrollbar thumb images."""
    w, h = img.width(), img.height()
    r = thickness / 2.0
    cx, top, bot = w / 2.0, h / 2.0 - 0.5, h / 2.0 + 0.5      # the straight middle part
    rows = []
    for y in range(h):
        py = y + 0.5
        dy = top - py if py < top else (py - bot if py > bot else 0.0)
        row = []
        for x in range(w):
            d = math.hypot(x + 0.5 - cx, dy)
            row.append(blend(bg, fg, max(0.0, min(1.0, r - d + 0.5))))
        rows.append("{" + " ".join(row) + "}")
    img.put(" ".join(rows), to=(0, 0))


class ModernProgress(tk.Canvas):
    """Rounded, animated progress bar.

    It glides toward real milestones (advance) and keeps creeping slowly between
    them, so it never looks frozen during a long step. finish() runs it to 100%
    (green on success, red on failure); finish(None) empties it (cancelled).
    """

    TICK_MS = 16     # ~60 fps; the motion below is scaled by real time, so its speed doesn't change
    STEP_S = 0.020   # the rates below are per 20 ms (the bar's original tick)
    CREEP = 0.0016   # share of the remaining gap closed per 20 ms (about a 12 s time constant)

    def __init__(self, parent, height=12, thick=8, on_percent=None):
        super().__init__(parent, height=height, highlightthickness=0, bd=0)
        self.thick = thick
        self.on_percent = on_percent
        self.value = 0.0        # what is drawn
        self.target = 0.0       # where the drawn value is heading
        self.cap = 0.9          # slow creep never passes this
        self.speed = 1.0
        self.running = False
        self.finishing = False
        self.result = None      # True / False after finish, None otherwise
        self.phase = 0.0
        self._job = None
        self._label = None
        self.colors = dict(bg="#16181d", trough="#2a2e38", fill="#4c8dff",
                           good="#3ecf8e", bad="#ff6b6b")
        self.bind("<Configure>", lambda _e: self._draw())

    # ---- control -----------------------------------------------------------
    def set_colors(self, **kw):
        self.colors.update(kw)
        self.configure(bg=self.colors["bg"])
        self._draw()

    def begin(self):
        self.running, self.finishing, self.result = True, False, None
        self.value = self.target = 0.0
        self.cap, self.speed = 0.9, 1.0
        self._report()
        self._kick()

    def advance(self, milestone, cap=None, speed=None):
        """Move to a real milestone (0-1). cap: where slow creep may reach until the
        next milestone. speed: multiplier for the creep rate."""
        if not self.running or self.finishing:
            return
        self.target = max(self.target, min(float(milestone), 0.99))
        if cap is not None:
            self.cap = min(max(float(cap), self.target), 0.99)
        if speed is not None:
            self.speed = float(speed)

    def finish(self, ok: "bool | None" = True):
        if ok is None:                      # cancelled: just empty the bar
            self.running = self.finishing = False
            self.value = self.target = 0.0
            self.result = None
            self._report()
            self._draw()
            return
        self.finishing, self.result = True, bool(ok)
        self._kick()

    # ---- animation ---------------------------------------------------------
    def _kick(self):
        if self._job is None:
            self._t0 = self._last = time.perf_counter()
            self._job = self.after(self.TICK_MS, self._tick)

    def _tick(self):
        self._job = None
        now = time.perf_counter()
        k = min(5.0, max(0.0, now - self._last) / self.STEP_S)     # how many 20 ms steps passed
        self._last = now

        def ease(rate):                     # 'close this share per step', over k steps
            return 1.0 - (1.0 - rate) ** k
        if self.finishing:
            self.target = 1.0
            self.value += max((1.0 - self.value) * ease(0.22), 0.012 * k)
            if self.value >= 0.999:
                self.value = 1.0
                self.running = self.finishing = False
        elif self.running:
            self.target += (self.cap - self.target) * ease(min(1.0, self.CREEP * self.speed))
            self.value += (self.target - self.value) * ease(0.18)
            self.phase = (self.phase + 0.011 * k) % 1.0
        self._report()
        self._draw()
        if self.running or self.finishing:
            self._job = self.after(frame_delay(self._t0, self.TICK_MS), self._tick)

    def _report(self):
        if self.running or self.finishing or self.result is not None:
            text = f"{min(int(self.value * 100 + 1e-6), 100)}%"
        else:
            text = ""
        if text != self._label:
            self._label = text
            if self.on_percent:
                self.on_percent(text)

    @aa_drawn
    def _draw(self):
        self.delete("all")
        w, H = self.winfo_width(), int(self.cget("height"))
        if w < 4:
            return
        t, cy, c = self.thick, H / 2, self.colors
        r = t / 2
        self.create_line(r, cy, w - r, cy, width=t, capstyle="round", fill=c["trough"])
        if self.value <= 0:
            return
        col = c["good"] if self.result is True else c["bad"] if self.result is False else c["fill"]
        fw = min(max(self.value * w, t), w)
        self.create_line(r, cy, fw - r, cy, width=t, capstyle="round", fill=col)
        if self.running and not self.finishing and fw > 4 * t:   # moving sheen = "working"
            sw = min(w * 0.16, 90)
            span = fw - 2 * r - sw
            if span > 0:
                pos = 0.5 - 0.5 * math.cos(2 * math.pi * self.phase)
                x0 = r + span * pos
                self.create_line(x0, cy, x0 + sw, cy, width=max(t - 2, 2), capstyle="round",
                                 fill=blend(col, "#ffffff", 0.30))


# Gradient sets for the pill tabs (left -> right), sampled from the material-style
# reference: coral/orange, purple/pink, violet. Tab n uses set n (cycling).
PILL_GRADIENTS = [("#ff6f5e", "#ffa45f"), ("#7a22f4", "#ff9ec0"), ("#7720ec", "#c24cff")]


def _hex_rgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (1, 3, 5))


class _PillDiskCache:
    """Finished pill pictures kept as PNGs between runs (render_pill is pure Python and the
    window has ~25 of them at start). Keyed by the drawing's arguments and a hash of
    render_pill's code, so a change to the drawing never reuses an old picture."""
    _data, _dirty, _tag = None, False, ""

    @classmethod
    def _path(cls):
        base = os.path.dirname(settings_path() or os.path.join(tempfile.gettempdir(), "x"))
        return os.path.join(base, "pill-cache.bin")

    @classmethod
    def load(cls):
        if cls._data is None:
            cls._tag = hashlib.md5(render_pill.__code__.co_code + repr(render_pill.__code__.co_consts).encode()
                                   ).hexdigest()[:12]
            cls._data = {}
            try:
                import marshal
                with open(cls._path(), "rb") as f:
                    d = marshal.loads(zlib.decompress(f.read()))
                if isinstance(d, dict) and d.get("tag") == cls._tag:
                    cls._data = d.get("pills", {})
            except Exception:
                pass
        return cls._data

    @classmethod
    def save(cls):
        if not cls._dirty or not cls._data:
            return
        try:
            import marshal
            pills = dict(list(cls._data.items())[-400:])         # the newest 400
            with open(cls._path(), "wb") as f:
                f.write(zlib.compress(marshal.dumps({"tag": cls._tag, "pills": pills}), 6))
            cls._dirty = False
        except Exception:
            pass


def pill_photo(master, w, h, grad, bg, state, chev, inner_bg, stroke):
    """render_pill as a PhotoImage, from the disk cache when it has it."""
    cache = _PillDiskCache.load()
    key = repr((w, h, grad, bg, state, chev, inner_bg, stroke))
    png = cache.get(key)
    if png is not None:
        try:
            return tk.PhotoImage(master=master, data=base64.b64encode(png).decode("ascii"), format="png")
        except tk.TclError:
            pass
    pixels = render_pill(w, h, grad, bg, state, chev, inner_bg=inner_bg, stroke=stroke)
    img = tk.PhotoImage(master=master, width=w, height=h)
    img.put(pixels, to=(0, 0))
    try:
        rgb = bytes.fromhex(pixels.translate(str.maketrans("", "", "{}# ")))
        if len(rgb) == w * h * 3:
            rgba = bytearray(w * h * 4)
            rgba[0::4], rgba[1::4], rgba[2::4] = rgb[0::3], rgb[1::3], rgb[2::3]
            rgba[3::4] = b"\xff" * (w * h)
            cache[key] = png_rgba_encode(w, h, bytes(rgba))
            _PillDiskCache._dirty = True
    except ValueError:
        pass
    return img


def render_pill(w, h, grad, bg, state, chevron_col, inner_bg=None, stroke=2):
    """Anti-aliased material-style pill button, as a Tk PhotoImage pixel string.
      state "rest":   gradient outline, chevron on the right
      state "hover":  outline + gradient-filled circle behind a white chevron
      state "active": whole pill filled with the gradient, white chevron
    grad = (left, right) colours; everything is pre-blended onto bg. inner_bg (a
    near-bg colour) fills the inside so it still takes clicks in glass mode."""
    g0, g1 = _hex_rgb(grad[0]), _hex_rgb(grad[1])
    B = _hex_rgb(bg)
    I = _hex_rgb(inner_bg or bg)
    ch = _hex_rgb(chevron_col) if chevron_col else None     # None = no arrow / hover circle
    r = h / 2.0
    ccx = w - r                                   # centre of the right-hand circle
    rc = r - max(3.0, h * 0.11)                   # hover circle radius (inset from the edge)
    s = h * 0.15                                  # chevron half-height
    hw = max(1.0, stroke * 0.75)                  # chevron stroke half-width
    p0, p1, p2 = (ccx - s * 0.45, r - s), (ccx + s * 0.45, r), (ccx - s * 0.45, r + s)

    def seg(qx, qy, a, b):
        ax, ay = a
        bx, by = b
        vx, vy = bx - ax, by - ay
        t = max(0.0, min(1.0, ((qx - ax) * vx + (qy - ay) * vy) / (vx * vx + vy * vy)))
        return math.hypot(qx - ax - t * vx, qy - ay - t * vy)

    def mix(c1, c2, t):
        return (c1[0] + (c2[0] - c1[0]) * t, c1[1] + (c2[1] - c1[1]) * t,
                c1[2] + (c2[2] - c1[2]) * t)

    def clamp(v):
        return 0.0 if v < 0 else (1.0 if v > 1 else v)

    def pixel(x, qy):
        """Full anti-aliased colour of one pixel (edges, hover circle, chevron)."""
        qx = x + 0.5
        dx = r - qx if qx < r else (qx - (w - r) if qx > w - r else 0.0)
        d = math.hypot(dx, qy - r)
        a_out = clamp(r - d + 0.5)
        g = grads[x]
        base = I if a_out >= 0.5 else B
        if state == "active":
            col = mix(base, g, a_out)
        else:
            cover = a_out - clamp((r - stroke) - d + 0.5)          # the outline ring
            if state == "hover" and ch is None:                   # no arrow: faint tint
                cover = max(cover, a_out * 0.16)
            elif state == "hover":
                cover = max(cover, clamp(rc - math.hypot(qx - ccx, qy - r) + 0.5))
            col = mix(base, g, cover)
        if ch is not None and qx > ccx - s and abs(qy - r) < s + 2:   # chevron area only
            cv = clamp(hw - min(seg(qx, qy, p0, p1), seg(qx, qy, p1, p2)) + 0.5)
            if cv:
                col = mix(col, ch, cv)
        return "#%02x%02x%02x" % (round(col[0]), round(col[1]), round(col[2]))

    # Fast path. Deep inside the pill every pixel is fully covered, so its colour depends
    # only on the column: mix(inner, gradient, t) with t = 1 (filled), 0.16 (hover tint
    # without an arrow) or 0 (outline only). Those are worked out once per column with the
    # same arithmetic as pixel(), and each row's inside span is filled from them; only the
    # anti-aliased edge, the hover circle and the chevron go through pixel(). Same output,
    # several times faster (theme switches redraw every pill button).
    grads = [mix(g0, g1, x / max(1, w - 1)) for x in range(w)]
    if state == "active":
        t_in, reach = 1.0, r - 0.5                 # a_out == 1 inside this radius
    else:
        t_in = 0.16 if (state == "hover" and ch is None) else 0.0
        reach = r - stroke - 0.5                   # inside the outline ring
    inside = []
    for g in grads:
        col = mix(I, g, t_in)
        inside.append("#%02x%02x%02x" % (round(col[0]), round(col[1]), round(col[2])))
    rows = []
    for y in range(h):
        qy = y + 0.5
        dy = abs(qy - r)
        xa, xb = w, -1                             # inside span, inclusive (empty by default)
        if dy <= reach:
            dxm = math.sqrt(reach * reach - dy * dy)
            xa = max(0, math.ceil(r - 0.5 - dxm) + 1)          # one pixel of margin each side
            xb = min(w - 1, math.floor(w - r + dxm - 0.5) - 1)
            if state == "hover" and ch is not None and dy < rc + 0.5:
                xb = min(xb, int(ccx - rc - 2))                # the hover circle starts here
            if ch is not None and dy < s + 2:
                xb = min(xb, int(ccx - s - 2))                 # the chevron starts here
        if xa > xb:
            row = [pixel(x, qy) for x in range(w)]
        else:
            row = ([pixel(x, qy) for x in range(xa)] + inside[xa:xb + 1] +
                   [pixel(x, qy) for x in range(xb + 1, w)])
        rows.append("{" + " ".join(row) + "}")
    return " ".join(rows)


class PillTabs(tk.Canvas):
    """A row of material-style pill buttons that drives a ttk.Notebook (whose own
    plain-text tabs are hidden). Each tab has its own gradient: resting = gradient
    outline with a chevron, hover = gradient circle behind the chevron, selected =
    filled with the gradient. Pills are rendered as anti-aliased images (cached);
    the label is drawn on top as text so it stays crisp."""

    def __init__(self, parent, notebook, px, secondary=False, no_arrow=(), gradients=None):
        self.nb, self.secondary, self.px = notebook, secondary, px
        self.no_arrow = set(no_arrow)    # tab labels drawn without the chevron
        self.gradients = dict(gradients or {})   # tab label -> (left, right) override
        self.pill_h = px(28 if secondary else 40)
        self.gap = px(8)
        self.pad_x = px(14)
        self.min_w = px(80)
        super().__init__(parent, height=self.pill_h + px(4), highlightthickness=0, bd=0)
        self.font = tkfont.Font(root=self, family=HEAD, size=11, weight="bold")
        self.c = None
        self.labels, self.spans, self.sel, self.hover = [], [], -1, None
        self._imgs = {}
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        notebook.bind("<<NotebookTabChanged>>", lambda _e: self.refresh(), add="+")

    def set_colors(self, c):
        # The image cache stays: its keys include the background and chevron colours, so
        # switching back to a theme seen before reuses the images instead of re-rendering.
        self.c = c
        self.configure(bg=c["bg"])
        self.refresh()

    def refresh(self):
        """Re-read the notebook's tabs and selection, then redraw."""
        try:
            tabs = self.nb.tabs()
            self.labels = [self.nb.tab(t, "text") for t in tabs]
            self.sel = self.nb.index(self.nb.select()) if tabs else -1
        except tk.TclError:
            self.labels, self.sel = [], -1
        x, self.spans = 1, []
        for text in self.labels:
            if text in self.no_arrow:        # just padding on both sides of the label
                w = max(2 * self.pad_x + self.font.measure(text), self.min_w)
            else:                            # left padding + label + chevron circle
                w = max(self.pad_x + self.font.measure(text) + self.px(10) + self.pill_h, self.min_w)
            self.spans.append((x, x + w))
            x += w + self.gap
        self._draw()

    def prewarm_jobs(self, other):
        """(tab index, width, state) pictures the tabs need right after switching to theme
        colours other, for pre-rendering in the background."""
        jobs = []
        for i, (x0, x1) in enumerate(getattr(self, "spans", [])):
            state = "active" if i == self.sel else "rest"
            jobs.append((i, x1 - x0, state))
        return jobs

    def _image(self, i, w, state, c=None):
        """Picture of tab i. c: another theme's colours (pre-rendering; no hover)."""
        hover_ok = c is None
        c = c or self.c
        grad = self.gradients.get(self.labels[i]) or PILL_GRADIENTS[i % len(PILL_GRADIENTS)]
        if hover_ok and state == "active" and i == self.hover:   # selected + hover: a touch brighter
            grad = (blend(grad[0], "#ffffff", 0.12), blend(grad[1], "#ffffff", 0.12))
        chev = c["text"] if state == "rest" else "#ffffff"
        if self.labels[i] in self.no_arrow:
            chev = None
        key = (w, self.pill_h, grad, c["bg"], state, chev)
        img = self._imgs.get(key)
        if img is None:
            if len(self._imgs) > 200:                    # bounded: tabs x states x themes is ~20
                self._imgs.clear()
            img = pill_photo(self, w, self.pill_h, grad, c["bg"], state, chev,
                             SideNav._hit_colour(c["bg"]), max(2, self.px(2)))
            self._imgs[key] = img
        return img

    def _draw(self):
        self.delete("all")
        c = self.c
        if not c:
            return
        cy = int(self.cget("height")) / 2
        y0 = int(cy - self.pill_h / 2)
        for i, (x0, x1) in enumerate(self.spans):
            selected, hover = i == self.sel, i == self.hover
            state = "active" if selected else ("hover" if hover else "rest")
            self.create_image(x0, y0, image=self._image(i, x1 - x0, state), anchor="nw")
            if self.labels[i] in self.no_arrow:      # no arrow: label centred in the pill
                text_cx = (x0 + x1) / 2
            else:                                    # centred left of the chevron circle
                text_cx = (x0 + self.pad_x + x1 - self.pill_h) / 2
            self.create_text(text_cx, cy, text=self.labels[i], font=self.font,
                             fill="#ffffff" if selected else c["text"])

    def _hit(self, x):
        for i, (x0, x1) in enumerate(self.spans):
            if x0 <= x <= x1:
                return i
        return None

    def _on_motion(self, e):
        i = self._hit(e.x)
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None else "arrow")
            self._draw()

    def _on_leave(self, _e):
        if self.hover is not None:
            self.hover = None
            self.configure(cursor="arrow")
            self._draw()

    def _on_click(self, e):
        i = self._hit(e.x)
        if i is None or i == self.sel:
            return
        try:
            self.nb.select(self.nb.tabs()[i])
        except tk.TclError:
            return
        self.sel = i        # instant feedback; the notebook event confirms it
        self._draw()


class GradientButton(tk.Canvas):
    """Material-style gradient pill button, a drop-in for ttk.Button (text=, command=,
    style=, state=, width= in characters; configure/cget/["key"] all work).
      style "Accent.TButton" (primary): filled with the gradient, white text
      style "TButton" (secondary):      gradient outline; hover fills the chevron circle
    Pressed and disabled states are drawn too. Buttons cycle through PILL_GRADIENTS
    in the order they are added to the same container, like the pill tabs."""

    _live = []
    _c = None
    _cache = {}

    def __init__(self, parent, text="", command=None, style="TButton", state="normal",
                 width=None, **kw):
        top = parent.winfo_toplevel()
        self.px = getattr(top, "px", lambda n: int(n))
        super().__init__(parent, height=self.px(36), width=self.px(80),
                         highlightthickness=0, bd=0, takefocus=1, **kw)
        self._text, self._command, self._style = str(text), command, style
        self._state, self._chars = state, width
        self.hover = self.pressed = False
        self.font = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.grad_index = sum(1 for b in GradientButton._live if b.master is parent)
        GradientButton._live.append(self)
        self.bind("<Destroy>", self._on_destroy)
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Enter>", lambda _e: self._set(hover=True))
        self.bind("<Leave>", lambda _e: self._set(hover=False, pressed=False))
        self.bind("<ButtonPress-1>", lambda _e: self._set(pressed=True))
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Return>", lambda _e: self.invoke())
        self.bind("<space>", lambda _e: self.invoke())
        self._resize()

    # ---- ttk.Button-compatible interface ----------------------------------------
    _OWN = ("text", "command", "style", "state", "width")

    def configure(self, cnf=None, **kw):
        if cnf:
            kw.update(cnf)
        changed = False
        for key in self._OWN:
            if key in kw:
                val = kw.pop(key)
                if key == "text":
                    self._text = str(val)
                elif key == "command":
                    self._command = val
                elif key == "style":
                    self._style = val
                elif key == "state":
                    self._state = str(val)
                    if self._state == "disabled":
                        self.hover = self.pressed = False
                else:
                    self._chars = val
                changed = True
        result = super().configure(**kw) if kw else None
        if changed:
            self._resize()
            self._draw()
        return result

    config = configure

    def cget(self, key):
        if key in self._OWN:
            return {"text": self._text, "command": self._command, "style": self._style,
                    "state": self._state, "width": self._chars}[key]
        return super().cget(key)

    def __getitem__(self, key):
        return self.cget(key)

    def invoke(self):
        if self._state != "disabled" and self._command:
            return self._command()

    # ---- theme ---------------------------------------------------------------------
    @classmethod
    def apply_colors(cls, c):
        # The cache is NOT cleared here: each image is keyed by everything that changes its
        # pixels (size, gradient, background, state, chevron colour), so images from the
        # other theme can't be shown by mistake, and switching back to a theme seen before
        # reuses them instead of redrawing every button pixel by pixel.
        cls._c = dict(c)
        for b in list(cls._live):
            try:
                b._draw()
            except tk.TclError:
                pass

    def _on_destroy(self, e):
        if e.widget is self and self in GradientButton._live:
            GradientButton._live.remove(self)

    def _parent_bg(self):
        """Background of the container, so the pill blends into cards and pages alike."""
        par = self.master
        try:                                                       # plain tk widgets (as #rrggbb:
            return self.winfo_rgb_hex(par.cget("bg"))              # it may be a name, e.g. a default)
        except tk.TclError:
            pass
        try:
            style = par.cget("style") or par.winfo_class()
            col = ttk.Style(self).lookup(style, "background")
            if col:
                return self.winfo_rgb_hex(col)
        except tk.TclError:
            pass
        return self._c["bg"]

    def winfo_rgb_hex(self, col):
        r, g, b = self.winfo_rgb(col)
        return "#%02x%02x%02x" % (r // 257, g // 257, b // 257)

    # ---- drawing ---------------------------------------------------------------------
    def _resize(self):
        h = self.px(36)
        tw = self.font.measure(self._text)
        if self._chars:
            tw = max(tw, int(self._chars) * self.font.measure("0"))
        w = self.px(18) + tw + self.px(8) + h            # padding + label + chevron circle
        if int(float(super().cget("width"))) != w:
            super().configure(width=w, height=h)

    def _set(self, hover=None, pressed=None):
        if self._state == "disabled":
            hover = pressed = False
        changed = False
        if hover is not None and hover != self.hover:
            self.hover, changed = hover, True
            self.configure(cursor="hand2" if hover else "")
        if pressed is not None and pressed != self.pressed:
            self.pressed, changed = pressed, True
        if changed:
            self._draw()

    def _release(self, e):
        was = self.pressed
        self._set(pressed=False)
        if was and 0 <= e.x < self.winfo_width() and 0 <= e.y < self.winfo_height():
            self.invoke()

    def set_style_quietly(self, style):
        """Change the style without redrawing (the caller redraws everything right after)."""
        self._style = style

    def _spec(self, c, bg, hover, pressed, style=None, disabled=None):
        """What the pill picture looks like for theme colours c on background bg:
        (cache key, text colour). Shared by drawing and by pre-rendering the other theme,
        which may ask for another style or enabled state than the button has right now."""
        w, h = int(float(super().cget("width"))), int(float(super().cget("height")))
        primary = (style or self._style).startswith("Accent")
        disabled = (self._state == "disabled") if disabled is None else disabled
        grad = PILL_GRADIENTS[self.grad_index % len(PILL_GRADIENTS)]
        if disabled:
            grey = blend(bg, c["muted"], 0.28 if primary else 0.5)
            grad, state = (grey, grey), ("active" if primary else "rest")
            chev = fg = blend(bg, c["muted"], 0.8)
        elif primary:
            state, chev, fg = "active", "#ffffff", "#ffffff"
            if pressed:
                grad = (blend(grad[0], "#000000", 0.12), blend(grad[1], "#000000", 0.12))
            elif hover:
                grad = (blend(grad[0], "#ffffff", 0.12), blend(grad[1], "#ffffff", 0.12))
        elif pressed:
            state, chev, fg = "active", "#ffffff", "#ffffff"
        elif hover:
            state, chev, fg = "hover", "#ffffff", c["text"]
        else:
            state, chev, fg = "rest", c["text"], c["text"]
        return (w, h, grad, bg, state, chev), fg

    def _render(self, key):
        """The pill picture for a cache key, from the cache or rendered and stored."""
        img = GradientButton._cache.get(key)
        if img is None:
            if len(GradientButton._cache) > 600:
                GradientButton._cache.clear()
            w, h, grad, bg, state, chev = key
            img = pill_photo(self, w, h, grad, bg, state, chev, SideNav._hit_colour(bg), max(2, self.px(2)))
            GradientButton._cache[key] = img
        return img

    @classmethod
    def prewarm_jobs(cls, cur, other, styles=None):
        """Pictures every live button may need right after switching from theme colours cur
        to other (resting state, enabled and greyed out: buttons grey out while a task runs),
        as (button, key) jobs. styles: {button: style it will have in the other theme}, for
        buttons whose style follows the theme. A button's background is matched to the
        palette entry it uses now; one that matches none is left to draw normally."""
        styles = styles or {}
        order = ("bg", "surface", "surface2", "sidebar", "select", "stripe", "checked", "border")
        jobs, seen = [], set()
        for b in list(cls._live):
            try:
                # tk.Canvas.cget: GradientButton.cget("width") is the width in characters
                if not b.winfo_exists() or int(float(tk.Canvas.cget(b, "width"))) < 4:
                    continue
                bg_now = b._parent_bg()
            except tk.TclError:
                continue
            name = next((k for k in order if cur.get(k) == bg_now), None)
            if name is None:
                continue
            for disabled in (b._state == "disabled", b._state != "disabled"):   # likely one first
                key, _fg = b._spec(other, other[name], False, False, styles.get(b), disabled)
                if key not in cls._cache and key not in seen:
                    seen.add(key)
                    jobs.append((b, key))
        return jobs

    def _draw(self):
        c = self._c
        if not c:
            return
        w, h = int(float(super().cget("width"))), int(float(super().cget("height")))
        if w < 4 or h < 4:
            return
        bg = self._parent_bg()
        super().configure(bg=bg)
        key, fg = self._spec(c, bg, self.hover, self.pressed)
        img = self._render(key)
        self.delete("all")
        self.create_image(0, 0, image=img, anchor="nw")
        text_cx = (self.px(18) + w - h - self.px(8) + self.px(8)) / 2
        self.create_text(text_cx, h / 2, text=self._text, font=self.font, fill=fg)


def round_rect(cv, x0, y0, x1, y1, r, **kw):
    """Filled rounded rectangle on a Canvas."""
    r = max(0, min(r, (x1 - x0) / 2, (y1 - y0) / 2))
    pts = [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1,
           x1 - r, y1, x0 + r, y1, x0, y1, x0, y1 - r, x0, y0 + r, x0, y0]
    return cv.create_polygon(pts, smooth=True, **kw)


class SideNav(tk.Canvas):
    grad: "typing.Any"                                # (palette keys of its fade; the App sets it)
    """Vertical navigation list that drives a ttk.Notebook (whose own tabs are hidden).
    headers maps a tab index to a small section label drawn above that item.
    set_badge() puts a small count/status pill on the right of an item."""

    def __init__(self, parent, notebook, px, headers=None, only=None, skip=()):
        self.nb, self.px, self.headers = notebook, px, dict(headers or {})
        self.only = {x.lower() for x in only} if only else None     # show just these tabs
        self.skip = {x.lower() for x in skip}                       # ...or hide these tabs
        self.compact, self._tip, self._tip_job = False, None, None
        self.row_h, self.head_h, self.gap = px(40), px(32), px(4)
        self.inset, self.text_x, self.radius, self.badge_h = px(10), px(60), px(10), px(20)
        self.icon_x = px(30)             # icons never move: the rail's purple panel is 60px wide
        super().__init__(parent, height=px(10), highlightthickness=0, bd=0)
        self.f_norm = tkfont.Font(root=self, family=FONT, size=10)
        self.f_sel = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_small = tkfont.Font(root=self, family=FONT, size=7, weight="bold")
        self.c = None
        self.grad = ("sidebar", "sidebar")              # palette keys: colour at its top, at its bottom
        self._aa_p = None                               # the painter, while _draw runs
        self.labels, self.rows, self.heads = [], [], []   # rows: (index, y0, y1)
        self.sel, self.hover, self.badges = -1, None, {}
        self._hp, self._hp_job = {}, None              # hover animation: row -> amount 0..1
        self.content_h = 0
        self.configure(yscrollincrement=1)
        self.fit = 1.0
        self.bind("<Configure>", self._on_resize)
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<MouseWheel>", self._on_wheel)
        notebook.bind("<<NotebookTabChanged>>", lambda _e: self.refresh(), add="+")

    @staticmethod
    def _hit_colour(hexcol):
        """Fill for click areas. It used to be one shade off the background so glass pixels
        stayed clickable (and showed as solid boxes); GlassCatcher now catches clicks that
        fall through see-through pixels, so the exact background colour is used."""
        return hexcol

    def set_colors(self, c):
        self.c = c
        self.configure(bg=c[self.grad[0]])
        self.refresh()

    def _bg_at(self, y):
        """The panel's colour at canvas height y. The gradient is fixed to what shows, so
        it stays put when the list scrolls."""
        c, (k0, k1) = self.c, self.grad
        h = max(1, self.winfo_height())
        return blend(c[k0], c[k1], max(0.0, min(1.0, (y - self.canvasy(0)) / h)))

    def set_compact(self, flag):
        """Icons-only mode (text hidden, tooltips on hover) for the collapsed sidebar."""
        self.compact = flag
        self._tip_hide()
        self.refresh()

    def _tip_hide(self):
        if self._tip_job:
            self.after_cancel(self._tip_job)
            self._tip_job = None
        if self._tip is not None:
            try:
                self._tip.destroy()
            except tk.TclError:
                pass
            self._tip = None

    def _tip_show(self, i):
        self._tip_job = None
        row = next((r for r in self.rows if r[0] == i), None)
        if not self.compact or row is None or not self.c:
            return
        text = self.labels[i] + (f"  ({self.badges[i][0]})" if i in self.badges else "")
        try:
            tw = tk.Toplevel(self)
            tw.wm_overrideredirect(True)
            tk.Label(tw, text=text, bg=self.c["select"], fg=self.c["text"], font=(FONT, 9),
                     padx=self.px(10), pady=self.px(5), bd=1, relief="solid").pack()
            x = self.winfo_rootx() + self.winfo_width() + self.px(6)
            y = self.winfo_rooty() + int((row[1] + row[2]) / 2 - self.canvasy(0)) - self.px(14)
            tw.wm_geometry(f"+{x}+{y}")
            self._tip = tw
        except tk.TclError:
            self._tip = None

    def set_badge(self, index, text, kind="warn"):
        if text:
            self.badges[index] = (text, kind)
        else:
            self.badges.pop(index, None)
        self._draw()

    def refresh(self):
        """Re-read the notebook's tabs and selection, lay the rows out, redraw."""
        try:
            tabs = self.nb.tabs()
            self.labels = [self.nb.tab(t, "text") for t in tabs]
            self.sel = self.nb.index(self.nb.select()) if tabs else -1
        except tk.TclError:
            self.labels, self.sel = [], -1
        # Shrink to fit: on a short window the rows, gaps and section labels tighten (down to
        # MIN_FIT of their size) so every item stays visible. Only below that does it scroll.
        need = self._layout(1.0)
        room = self.winfo_height()
        self.fit = 1.0
        if room > self.px(40) and need > room:
            self.fit = max(self.MIN_FIT, (room - self.px(8)) / (need - self.px(8)))
            self._layout(self.fit)
        self._laid_out_for = room
        self.configure(height=self.content_h, scrollregion=(0, 0, 1, self.content_h))
        self._clamp_scroll()
        self._reveal(self.sel)
        self._draw()

    MIN_FIT = 0.66

    def _layout(self, f):
        """Place rows and section labels with every height scaled by f; returns the total."""
        px = self.px
        y, self.rows, self.heads = px(4), [], []
        row_h, gap, head_h = self.row_h * f, self.gap * f, self.head_h * f
        for i in range(len(self.labels)):
            lab = self.labels[i].lower()
            if lab in self.skip or (self.only is not None and lab not in self.only):
                continue
            if i in self.headers:
                div_y = None
                if self.rows:                      # a section above: separate it with a line
                    div_y = y + px(8) * f
                    y += px(14) * f
                self.heads.append((self.headers[i], y + head_h * 0.68, div_y))
                y += head_h
            self.rows.append((i, y, y + row_h))
            y += row_h + gap
        self.content_h = int(y + px(4))
        return self.content_h

    def _on_resize(self, _e=None):
        """Height changed: lay out again (tighter or roomier); width only needs a redraw."""
        if self.winfo_height() != getattr(self, "_laid_out_for", None):
            self.refresh()
        else:
            self._clamp_scroll()
            self._draw()

    def _reveal(self, index):
        """Scroll just enough that the item at index (the open page) is in view."""
        row = next((r for r in self.rows if r[0] == index), None)
        h = self.winfo_height()
        if row is None or self._overflow() <= 0 or h < 10:
            return
        top, pad = self.canvasy(0), self.px(8)
        if row[1] - pad < top:
            self.yview_moveto(max(0, row[1] - pad) / self.content_h)
        elif row[2] + pad > top + h:
            self.yview_moveto(min(self._overflow(), row[2] + pad - h) / self.content_h)

    @aa_drawn
    def _draw(self):
        self.delete("all")
        c, px = self.c, self.px
        w = self.winfo_width()
        if not c or w < 4:
            return
        hi = c.get("side_hi", "#ffffff")      # the open page's name (greyer while the panel is dimmed)
        p = self._aa_p or AAPainter()           # (always the layer's painter: see aa_drawn)
        top, h = self.canvasy(0), max(1, self.winfo_height())
        # the panel's gradient (purple at the top fading to pink) under everything; it is
        # solid, so the whole row takes the pointer even when the window is frosted glass
        p.vgrad(0, top, w, top + h, 0, c[self.grad[0]], c[self.grad[1]])
        for text, y, div_y in self.heads:
            if self.compact:        # no room for the section name: the divider stands in for it
                self._divider(px(14), w - px(14), y - px(4))
            else:                   # a small, widely spaced label; no line above it
                self.create_text(px(24), y, anchor="w", text="\u2009".join(text), font=self.f_small,
                                 fill=blend(self._bg_at(y), c["side_fg"], 0.6))
        for i, y0, y1 in self.rows:
            selected = i == self.sel
            e = 0.0 if selected else self._hover_amount(i)   # animated hover, 0..1
            cy = (y0 + y1) / 2
            here = self._bg_at(cy)                          # the gradient behind this row
            fill = here
            if selected:
                # a full pill tinted with the accent colour, with a soft outline of it
                self._pill(p, self.inset, y0, w - self.inset, y1, blend(here, c["accent"], 0.17),
                           blend(here, c["accent"], 0.45))
            elif e > 0.01:
                # hover: the soft highlight eases in while widening from 94% to full width,
                # and a faint marker grows on the edge (a hint of the selected one)
                shrink = (w - 2 * self.inset) * 0.03 * (1 - e)
                fill = blend(here, c["side_fg"], 0.10 * e)
                self._pill(p, self.inset + shrink, y0, w - self.inset - shrink, y1, fill)
            slide = 0                                       # (the name and icon stay put)
            icon_x = self.icon_x + slide
            row_bg = blend(here, c["accent"], 0.17) if selected else fill
            row_fg = hi if selected else blend(c["side_fg"], hi, e)
            if selected or self.compact:
                self._icon(self.labels[i], icon_x, cy, row_fg, row_bg)
            elif e > 0.02:              # the full sidebar shows only the open page's icon;
                self._icon(self.labels[i], icon_x, cy, blend(row_bg, row_fg, e), row_bg)   # others fade in on hover
            badge = self.badges.get(i)
            if not self.compact:
                font = self.f_sel if selected else self.f_norm
                label = self.labels[i]
                if badge:                         # stop the name before the badge instead of under it
                    bw = max(self.f_small.measure(badge[0]) + px(14), self.badge_h)
                    room = (w - self.inset - px(10) - bw) - px(6) - (self.text_x + px(4))   # room for the slide too
                    if font.measure(label) > room:
                        while label and font.measure(label + "…") > room:
                            label = label[:-1]
                        label = label.rstrip() + "…"
                self.create_text(self.text_x + slide, cy, anchor="w", text=label, font=font,
                                 fill=hi if selected else blend(c["side_fg"], hi, e))
            if badge and self.compact:      # small status dot on the icon's corner
                col = c.get(self.BADGE_COLOURS.get(badge[1], ""), c["side_fg"])
                self.create_oval(icon_x + px(6), cy - px(12), icon_x + px(14), cy - px(4),
                                 fill=col, outline=row_bg, width=px(2))
            elif badge:
                text, kind = badge
                col = c.get(self.BADGE_COLOURS.get(kind, ""), c["side_fg"])
                bw = max(self.f_small.measure(text) + px(14), self.badge_h)
                bx1 = w - self.inset - px(10)
                self._pill(p, bx1 - bw, cy - self.badge_h / 2, bx1, cy + self.badge_h / 2,
                           blend(row_bg, c["side_fg"], 0.18))
                self.create_text(bx1 - bw / 2, cy, text=text, font=self.f_small, fill=col)
        self._scroll_thumb()

    BADGE_COLOURS = {"warn": "warn", "good": "good", "bad": "bad"}     # badge kind -> palette key

    def _pill(self, p, x0, y0, x1, y1, fill, edge=None):
        """A capsule (fully round ends) from (x0, y0) to (x1, y1), with an optional 1 px edge:
        a thick round-ended line, which the painter draws as a true half-circle at each end."""
        h = y1 - y0
        cy, r = (y0 + y1) / 2, h / 2
        a, b = x0 + r, max(x0 + r + 0.01, x1 - r)
        if edge:
            p.line((a, cy, b, cy), edge, h, cap="round")
            h -= 2 * max(1.0, self.px(1))
        p.line((a, cy, b, cy), fill, h, cap="round")

    # ---- scrolling (only when the list is taller than the space it gets) ----------
    def _overflow(self):
        return max(0, getattr(self, "content_h", 0) - self.winfo_height())

    def _clamp_scroll(self):
        over = self._overflow()
        top = self.canvasy(0)
        if over <= 0 and top:
            self.yview_moveto(0)
        elif over > 0 and top > over:
            self.yview_moveto(over / self.content_h)

    def _on_wheel(self, e):
        over = self._overflow()
        if over <= 0:
            return
        top = max(0, min(over, self.canvasy(0) - (e.delta / 120) * self.px(44)))
        self.yview_moveto(top / self.content_h)
        self._tip_hide()
        self.hover = self._hit(e.y)
        self._draw()                                    # the list moved: redraw at the new place
        self._animate_hover()                           # and ease onto the row now under the pointer

    def _scroll_thumb(self):
        """Slim scroll indicator on the right edge while the list is scrolled/scrollable."""
        over = self._overflow()
        if over <= 0:
            return
        c, px = self.c, self.px
        h, top = self.winfo_height(), self.canvasy(0)
        thumb = max(px(24), h * h / self.content_h)
        y0 = top + px(4) + (h - px(8) - thumb) * (top / over)
        x = self.winfo_width() - px(4)
        self.create_line(x, y0, x, y0 + thumb, width=max(3, px(3)), capstyle="round",
                         fill=blend(self._bg_at(y0 + thumb / 2), c["side_fg"], 0.4))

    def _divider(self, x0, x1, y):
        """Hairline between sidebar sections that fades out at both ends (drawn as short
        segments, strongest in the middle), a light line on the purple panel."""
        c, n = self.c, 32
        width = max(1, self.px(1))
        for k in range(n):
            t = (k + 0.5) / n
            strength = math.sin(math.pi * t) ** 0.8              # 0 at the ends, 1 in the middle
            self.create_line(x0 + (x1 - x0) * k / n, y, x0 + (x1 - x0) * (k + 1) / n + 1, y,
                             width=width, fill=blend(self._bg_at(y), c["side_fg"], 0.32 * strength))

    def _icon(self, label, cx, cy, col, bg):
        """Small custom vector icon per tab, drawn from canvas shapes (no image files).
        Sizes are exact (not rounded to whole pixels, which made the small details uneven
        and blocky) and strokes end round; the canvases that use it paint it anti-aliased."""
        scale = self.px(100) / 100.0
        px = lambda n: n * scale                                        # noqa: E731
        r = px(8)
        lw = max(1.0, px(2))
        thin = max(1.0, px(1.2))
        L = label.lower()
        if L.startswith("driver"):      # microchip: body + pins + core
            b = px(5)
            for k in (-px(3), px(3)):
                self.create_line(cx + k, cy - r, cx + k, cy - b, fill=col, width=lw, capstyle="round")
                self.create_line(cx + k, cy + b, cx + k, cy + r, fill=col, width=lw, capstyle="round")
                self.create_line(cx - r, cy + k, cx - b, cy + k, fill=col, width=lw, capstyle="round")
                self.create_line(cx + b, cy + k, cx + r, cy + k, fill=col, width=lw, capstyle="round")
            round_rect(self, cx - b, cy - b, cx + b, cy + b, px(3), fill=bg, outline=col, width=lw)
            round_rect(self, cx - px(2), cy - px(2), cx + px(2), cy + px(2), px(1.2), fill=col, outline="")
        elif L.startswith("program"):   # app grid; the 4th tile is hollow ("new app")
            t, g = px(6), px(1)
            for dx, dy in ((-1, -1), (1, -1), (-1, 1)):
                x0 = cx + (g if dx > 0 else -g - t)
                y0 = cy + (g if dy > 0 else -g - t)
                round_rect(self, x0, y0, x0 + t, y0 + t, px(2), fill=col, outline="")
            round_rect(self, cx + g, cy + g, cx + g + t, cy + g + t, px(2), fill=bg, outline=col, width=thin)
        elif L.startswith("python"):    # two interlocking blocks with eyes
            t = px(10)
            round_rect(self, cx - r, cy - r, cx - r + t, cy - r + t, px(4), fill=col, outline="")
            round_rect(self, cx + r - t, cy + r - t, cx + r, cy + r, px(4), fill=col, outline="")
            self.create_oval(cx - r + px(2), cy - r + px(2), cx - r + px(4), cy - r + px(4), fill=bg, outline="")
            self.create_oval(cx + r - px(4), cy + r - px(4), cx + r - px(2), cy + r - px(2), fill=bg, outline="")
        elif L.startswith(".net"):      # rounded badge with N
            round_rect(self, cx - r, cy - r, cx + r, cy + r, px(4), fill=col, outline="")
            self.create_text(cx, cy, text="N", font=self.f_small, fill=bg)
        elif L.startswith("vc"):        # hexagon with C+
            pts = []
            for k in range(6):
                a = math.radians(60 * k - 30)
                pts += [cx + r * 1.05 * math.cos(a), cy + r * 1.05 * math.sin(a)]
            self.create_polygon(pts, fill=col, outline=col)
            self.create_text(cx, cy, text="C+", font=self.f_small, fill=bg)
        elif L.startswith("startup"):    # power symbol: open ring + bar
            self.create_arc(cx - r, cy - r + px(1), cx + r, cy + r + px(1), start=125, extent=290,
                            style="arc", outline=col, width=lw)
            self.create_line(cx, cy - r - px(1), cx, cy + px(1), fill=col, width=lw, capstyle="round")
        elif L.startswith("shutdown"):   # clock face with hands
            self.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=lw)
            self.create_line(cx, cy, cx, cy - px(5), fill=col, width=lw, capstyle="round")
            self.create_line(cx, cy, cx + px(4), cy + px(1), fill=col, width=lw, capstyle="round")
        elif L.startswith("welcome"):    # sparkle: a four-point star and a small twin
            pts = []
            for k in range(8):
                a = math.radians(45 * k - 90)
                rr = r * (1.0 if k % 2 == 0 else 0.3)
                pts += [cx - px(1) + rr * math.cos(a), cy + px(1) + rr * math.sin(a)]
            self.create_polygon(pts, fill=col, outline=col)
            pts = []
            for k in range(8):
                a = math.radians(45 * k - 90)
                rr = px(3.5) * (1.0 if k % 2 == 0 else 0.3)
                pts += [cx + px(6) + rr * math.cos(a), cy - px(6) + rr * math.sin(a)]
            self.create_polygon(pts, fill=col, outline=col)
        elif L.startswith("dashboard"):  # four tiles, one tall
            g = px(1.5)
            round_rect(self, cx - r, cy - r, cx - g, cy + px(2), px(2), fill=col, outline="")
            round_rect(self, cx + g, cy - r, cx + r, cy - px(3), px(2), fill=col, outline="")
            round_rect(self, cx + g, cy - px(1), cx + r, cy + r, px(2), fill=bg, outline=col, width=thin)
            round_rect(self, cx - r, cy + px(5), cx - g, cy + r, px(2), fill=col, outline="")
        elif L.startswith("monitor"):    # screen with a pulse line + stand
            round_rect(self, cx - r, cy - px(7), cx + r, cy + px(4), px(2), fill=bg, outline=col, width=lw)
            self.create_line(cx - px(5), cy - px(1), cx - px(2), cy - px(1), cx, cy - px(4),
                             cx + px(2), cy + px(1), cx + px(5), cy - px(2), fill=col, width=thin, capstyle="round")
            self.create_line(cx, cy + px(4), cx, cy + px(7), fill=col, width=lw)
            self.create_line(cx - px(4), cy + px(8), cx + px(4), cy + px(8), fill=col, width=lw,
                             capstyle="round")
        elif L.startswith("junk"):       # magnifier over a document
            round_rect(self, cx - r, cy - r, cx + px(3), cy + px(5), px(2), fill="", outline=col, width=thin)
            self.create_line(cx - px(5), cy - px(4), cx - px(1), cy - px(4), fill=col, width=thin, capstyle="round")
            self.create_line(cx - px(5), cy - px(1), cx - px(1), cy - px(1), fill=col, width=thin, capstyle="round")
            self.create_oval(cx - px(1), cy - px(1), cx + px(6), cy + px(6), fill=bg, outline=col, width=lw)
            self.create_line(cx + px(5), cy + px(5), cx + r, cy + r, fill=col, width=lw, capstyle="round")
        elif L.startswith("uninstall"):  # trash can: lid, handle, body, slats
            self.create_line(cx - r, cy - px(4), cx + r, cy - px(4), fill=col, width=lw, capstyle="round")
            round_rect(self, cx - px(2.5), cy - r, cx + px(2.5), cy - px(3), px(1.5), fill="", outline=col, width=thin)
            self.create_polygon(cx - px(6), cy - px(2), cx + px(6), cy - px(2),
                                cx + px(5), cy + r, cx - px(5), cy + r, fill=col, outline=col, width=thin)
            for k in (-px(2), px(2)):
                self.create_line(cx + k, cy + px(0.5), cx + k, cy + px(5), fill=bg, width=thin, capstyle="round")
        elif L.startswith("setting"):   # gear: eight teeth, ring, hub
            for k in range(8):
                a = math.radians(45 * k)
                self.create_line(cx + math.cos(a) * px(5), cy + math.sin(a) * px(5),   # square teeth
                                 cx + math.cos(a) * r, cy + math.sin(a) * r,
                                 fill=col, width=max(lw, px(3)))
            self.create_oval(cx - px(5.5), cy - px(5.5), cx + px(5.5), cy + px(5.5), fill=col, outline="")
            self.create_oval(cx - px(2), cy - px(2), cx + px(2), cy + px(2), fill=bg, outline="")
        elif L.startswith("clean"):     # broom: handle + bristle head + sparkle
            self.create_line(cx + r, cy - r, cx - px(1), cy + px(1), fill=col, width=lw, capstyle="round")
            self.create_polygon(cx - px(2), cy - px(1), cx + px(1), cy + px(2),
                                cx - px(3), cy + r, cx - r, cy + px(2), fill=col, outline=col, width=thin)
            self.create_line(cx - px(2), cy + px(3), cx - px(4), cy + px(7), fill=bg, width=thin, capstyle="round")
            self.create_line(cx - px(5), cy + px(2), cx - px(6), cy + px(6), fill=bg, width=thin, capstyle="round")
        else:
            self.create_oval(cx - px(3), cy - px(3), cx + px(3), cy + px(3), fill=col, outline="")

    def _hit(self, y):
        y = self.canvasy(y)                       # pointer position -> list position when scrolled
        for i, y0, y1 in self.rows:
            if y0 <= y <= y1:
                return i
        return None

    def _on_motion(self, e):
        i = self._hit(e.y)
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None else "arrow")
            self._tip_hide()
            if self.compact and i is not None:
                self._tip_job = self.after(350, lambda: self._tip_show(i))
            self._animate_hover()

    def _on_leave(self, _e):
        self._tip_hide()
        if self.hover is not None:
            self.hover = None
            self.configure(cursor="arrow")
            self._animate_hover()

    def _on_click(self, e):
        self._tip_hide()
        i = self._hit(e.y)
        if i is None or i == self.sel:
            return
        try:
            self.nb.select(self.nb.tabs()[i])
        except tk.TclError:
            return
        self.sel = i
        self._draw()

    # ---- hover animation --------------------------------------------------------------
    HOVER_IN, HOVER_OUT = 0.15, 0.20             # seconds to fade a row's hover in / out

    def _animate_hover(self):
        """Ease every row's hover amount towards its target (1 under the pointer, 0 elsewhere)
        about 60 times a second, until all have arrived. Leaving one row and entering the
        next cross-fades them."""
        if not windows_animations_on():
            self._hp = {self.hover: 1.0} if self.hover is not None and self.hover != self.sel else {}
            self._draw()
            return
        if getattr(self, "_hp_job", None) is not None:
            return                                      # already running: it picks up the new target
        t0 = last = time.perf_counter()

        def tick():
            nonlocal last
            now = time.perf_counter()
            dt, last = now - last, now
            moving = False
            for i in set(self._hp) | ({self.hover} if self.hover is not None else set()):
                target = 1.0 if (i == self.hover and i != self.sel) else 0.0
                p = self._hp.get(i, 0.0)
                p = min(target, p + dt / self.HOVER_IN) if p < target else max(target, p - dt / self.HOVER_OUT)
                if p > 0:
                    self._hp[i] = p
                else:
                    self._hp.pop(i, None)
                moving = moving or p != target
            self._draw()
            self._hp_job = self.after(frame_delay(t0, 16), tick) if moving else None
        tick()

    def _hover_amount(self, i):
        """Eased hover amount 0..1 of row i (fast at first, settling softly)."""
        p = getattr(self, "_hp", {}).get(i, 0.0)
        return 1 - (1 - p) ** 3


def windows_animations_on():
    """False when Windows' 'Animation effects' setting is off (Settings > Accessibility >
    Visual effects); the app's hover animations then switch instantly instead."""
    try:
        on = ctypes.c_int(1)
        ctypes.windll.user32.SystemParametersInfoW(0x1042, 0, ctypes.byref(on), 0)  # SPI_GETCLIENTAREAANIMATION
        return bool(on.value)
    except Exception:
        return True


class SideLogo(tk.Canvas):
    """The sidebar's logo, drawn: a round purple badge with the chip symbol, and beside it a
    small 'PRO' over a bold 'Driver Updater'. The collapsed rail shows the badge alone."""

    def __init__(self, parent, px):
        super().__init__(parent, width=px(210), height=px(36), highlightthickness=0, bd=0)
        self.px, self.c, self.compact, self.dim = px, None, False, 0.0
        self._aa_p = None
        self.f_small = tkfont.Font(root=self, family=FONT, size=8, weight="bold")     # (the chip symbol's too)
        self.f_pro = tkfont.Font(root=self, family=FONT, size=7, weight="bold")
        self.f_name = tkfont.Font(root=self, family=HEAD, size=12, weight="bold")

    def show(self, c, compact, dim=0.0):
        """Colours, full or badge-only, and how greyed out (0..1) the sidebar is."""
        self.c, self.compact, self.dim = c, compact, dim
        self.configure(width=self.px(36 if compact else 210))
        self.redraw()

    @aa_drawn
    def redraw(self):
        c, px, p = self.c, self.px, self._aa_p
        self.delete("all")
        if not c or p is None:
            return
        bg = c["sidebar"]
        self.configure(bg=bg)
        grey = lambda col: blend(col, blend(bg, c["side_fg"], 0.5), 0.8 * self.dim)   # noqa: E731
        h = int(self.cget("height"))
        r = px(15)
        cx, cy = px(16), h / 2
        p.radial(cx, cy, r, grey("#6444ee"), grey("#b790ff"), cx + r * 0.55, cy - r * 0.6, 0.0)
        SideNav._icon(self, "Drivers", cx, cy, "#ffffff", grey("#8a5fff"))   # type: ignore[arg-type]
        if not self.compact:
            tx = px(44)
            self.create_text(tx, cy - px(10), anchor="w", text="\u2009".join("PRO"), font=self.f_pro,
                             fill=grey(c["side_hi"]))
            self.create_text(tx, cy + px(5), anchor="w", text="Driver Updater", font=self.f_name,
                             fill=grey(c["text"]))


class SideWho(tk.Canvas):
    """Bottom of the sidebar: the Gene Apps wordmark, centred under a hairline. Lower case,
    'gene' bold and 'apps' regular; the last e of gene is drawn: a ring whose crossbar runs
    on across the gap and ends in a dot before 'apps', linking the two words. The
    collapsed rail shows that e on its own."""

    def __init__(self, parent, px):
        super().__init__(parent, height=px(62), highlightthickness=0, bd=0)
        self.px, self.c, self.compact = px, None, False
        self._aa_p = None
        self.f_b = tkfont.Font(root=self, family=FONT, size=-px(19), weight="bold")
        self.f_r = tkfont.Font(root=self, family=FONT, size=-px(19))
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_colors(self, c):
        self.c = c
        self.redraw()

    def set_compact(self, flag):
        self.compact = flag
        self.redraw()

    def _mark(self, p, x, base, em, ink, accent, tail):
        """The drawn e: its left edge at x, sitting on the baseline. tail: how far its
        crossbar runs on past the ring (0: just the e). Returns the ring's right edge."""
        sw = em * 0.105                                   # stroke, matching the bold letters
        r = em * 0.272 - sw / 2                           # ring radius (x-height tall)
        cx, cy = x + r + sw / 2, base - em * 0.273
        # the bowl: open on the lower right, as an e is
        p.arc(cx - r, cy - r, cx + r, cy + r, 0, 316, ink, sw)
        bar_end = cx + r + tail
        p.line((cx - r, cy, bar_end, cy), accent, sw, cap="round")
        if tail:
            d = sw * 0.95                                 # the dot the crossbar runs into
            p.oval(bar_end + sw * 1.1 - d, cy - d, bar_end + sw * 1.1 + d, cy + d, fill=accent)
        return cx + r + sw / 2

    @aa_drawn
    def redraw(self):
        c, px, p = self.c, self.px, self._aa_p
        self.delete("all")
        if not c or p is None:
            return
        bg = c["sidebar2"]
        self.configure(bg=bg)
        w, h = self.winfo_width(), self.winfo_height()
        self.create_line(0, 0, w, 0, fill=blend(bg, c["side_fg"], 0.2), width=1)
        # white on the dark panel, light purple on the light one
        dark = sum(int(bg[k:k + 2], 16) for k in (1, 3, 5)) < 3 * 128
        ink = hi = "#ffffff" if dark else blend(c["accent"], "#ffffff", 0.2)
        em = px(19)
        asc = self.f_b.metrics("ascent")
        base = h / 2 + em * 0.30                          # x-height centred in the strip
        if self.compact:
            sw = em * 0.105
            ring = 2 * (em * 0.272)
            self._mark(p, (w - ring) / 2 - sw / 2 + 0.5, base + em * 0.02, em, ink, hi, 0)
            return
        tail = em * 0.34
        g_w = self.f_b.measure("gen")
        ring = 2 * (em * 0.272)
        a_gap = em * 0.36                                 # from the ring to 'apps' (the dot sits in it)
        a_w = self.f_r.measure("apps")
        total = g_w + em * 0.02 + ring + a_gap + a_w
        x = (w - total) / 2
        self.create_text(x, base - asc, anchor="nw", text="gen", font=self.f_b, fill=ink)
        x += g_w + em * 0.02
        right = self._mark(p, x, base, em, ink, hi, tail)
        self.create_text(right + a_gap - em * 0.02, base - asc, anchor="nw", text="apps", font=self.f_r, fill=ink)


class HamburgerButton(tk.Canvas):
    """Three-line menu button that collapses / expands the sidebar."""

    def __init__(self, parent, px, command):
        self.px = px
        super().__init__(parent, width=px(40), height=px(32), highlightthickness=0, bd=0, cursor="hand2")
        self.command, self.hover = command, False
        self.col = {"bg": "#000000", "line": "#888888", "hi": "#ffffff", "hover": "#222222"}
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<Button-1>", lambda _e: self.command())

    def set_colors(self, c):
        self.col = {"bg": c["sidebar"], "line": c["side_fg"], "hi": c.get("side_hi", "#ffffff"),
                    "hover": blend(c["sidebar"], c["side_fg"], 0.16)}
        self.configure(bg=c["sidebar"])
        self._draw()

    def _set_hover(self, on):
        self.hover = on
        self._draw()

    def _draw(self):
        self.delete("all")
        px, c = self.px, self.col
        w, h = px(40), px(32)
        if self.hover:
            round_rect(self, 0, 0, w, h, px(8), fill=c["hover"], outline="")
        for k in (-1, 0, 1):
            y = h / 2 + k * px(5.5)
            self.create_line(px(11), y, w - px(11), y, fill=c["hi"] if self.hover else c["line"],
                             width=max(2, px(2)), capstyle="round")


class WindowControls(tk.Canvas):
    """Minimise / maximise / close drawn into the page, replacing the removed title bar."""

    def __init__(self, parent, px, app):
        self.px, self.app = px, app
        self.bw = px(46)
        super().__init__(parent, width=self.bw * 3, height=px(32), highlightthickness=0, bd=0)
        self.hover, self.c = None, None
        self.bind("<Motion>", lambda e: self._set_hover(self._which(e.x)))
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def _which(self, x):
        return max(0, min(2, int(x // self.bw)))

    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["bg"])
        self._draw()

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            self._draw()

    def _click(self, e):
        (self.app.minimize, self.app.toggle_maximize, self.app.close_app)[self._which(e.x)]()

    @aa_drawn
    def _draw(self):
        self.delete("all")
        if not self.c:
            return
        px, c, h = self.px, self.c, self.px(32)
        for i in range(3):
            x0 = i * self.bw
            cx, cy = x0 + self.bw / 2, h / 2
            col = c["muted"]
            if self.hover == i:
                red = i == 2
                self.create_rectangle(x0, 0, x0 + self.bw, h, outline="",
                                      fill="#e81123" if red else blend(c["bg"], c["text"], 0.10))
                col = "#ffffff" if red else c["text"]
            w, a = max(1, px(1)), px(5)
            if i == 0:
                self.create_line(cx - a, cy, cx + a, cy, fill=col, width=w)
            elif i == 1:
                if self.app.state() == "zoomed":
                    self.create_rectangle(cx - a + px(2), cy - a, cx + a, cy + a - px(2), outline=col, width=w)
                    self.create_rectangle(cx - a, cy - a + px(2), cx + a - px(2), cy + a, outline=col,
                                          width=w, fill=c["bg"] if self.hover != 1 else blend(c["bg"], c["text"], 0.10))
                else:
                    self.create_rectangle(cx - a, cy - a, cx + a, cy + a, outline=col, width=w)
            else:
                self.create_line(cx - a, cy - a, cx + a, cy + a, fill=col, width=w)
                self.create_line(cx - a, cy + a, cx + a, cy - a, fill=col, width=w)


class IconCanvas(tk.Canvas):
    """The same per-tab icon as the sidebar, drawn larger beside the page title."""
    _icon = SideNav._icon

    def __init__(self, parent, px, scale=1.7):
        self.px = lambda n: int(round(px(n) * scale))
        self.size = self.px(18)
        super().__init__(parent, width=self.size, height=self.size, highlightthickness=0, bd=0)
        self.f_small = tkfont.Font(root=self, family=HEAD, size=9, weight="bold")

    @aa_drawn
    def show(self, label, col, bg):
        self.configure(bg=bg)
        self.delete("all")
        self._icon(label, self.size / 2, self.size / 2, col, bg)


class PackageTab(ttk.Frame):
    """One software tab: a table of items, a Check button and an Update button."""

    STATUS_TEXT = {"update": "Update available", "ok": "Up to date", "eol": "Out of support",
                   "info": "Info", "unknown": "Couldn't compare", "manual": "Update manually",
                   "untracked": "Can't be compared"}
    STATUS_TAG = {"update": "st_update", "ok": "st_ok", "eol": "st_update",
                  "info": "st_info", "unknown": "st_info", "manual": "st_update"}

    def __init__(self, app, parent, title, checker, blurb, default_url=None,
                 url_label="Open download page"):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(14), 0, 0))
        self.app, self.label, self.checker = app, title, checker
        self.default_url = default_url
        self.rows, self.selected, self.parity = {}, set(), {}
        self.checked, self.enabled, self.note = False, True, ""

        ttk.Label(self, text=blurb, style="Muted.TLabel", wraplength=px(1000),
                  justify="left").pack(anchor="w", pady=(0, px(10)))

        bar = ttk.Frame(self, style="App.TFrame")
        bar.pack(fill="x", pady=(0, px(10)))
        self.btn_check = GradientButton(bar, text="Scan now", style="Accent.TButton",
                                    command=self.start_check)
        self.btn_check.pack(side="left")
        self.btn_all = GradientButton(bar, text="Select all updates", command=self.select_all)
        self.btn_all.pack(side="left", padx=(px(8), 0))
        if default_url:
            GradientButton(bar, text=url_label, command=self.open_page).pack(side="left", padx=(px(8), 0))
        self.btn_update = GradientButton(bar, text="Update selected (0)", style="Accent.TButton",
                                     command=self.start_update, state="disabled")
        self.btn_update.pack(side="right")

        card = tk.Frame(self, highlightthickness=1, bd=0)
        card.pack(fill="both", expand=True)
        app._cards.append(card)
        cols = ("sel", "name", "id", "installed", "latest", "status")
        self.tree = ttk.Treeview(card, columns=cols, show="headings", selectmode="browse", height=7)
        for c, text, w, anchor in [("sel", "", 46, "center"), ("name", "Name", 330, "w"),
                                   ("id", "Package ID", 250, "w"), ("installed", "Installed", 120, "w"),
                                   ("latest", "Latest", 120, "w"), ("status", "Status", 150, "w")]:
            self.tree.heading(c, text=text, anchor=typing.cast(typing.Any, anchor))
            self.tree.column(c, width=px(w), anchor=typing.cast(typing.Any, anchor), minwidth=px(40), stretch=(c == "name"))
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<space>", self._on_space)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.empty = ttk.Label(card, text="Press 'Scan now' to check for updates.", style="Empty.TLabel",
                               justify="center")
        self.empty.place(relx=0.5, rely=0.45, anchor="center")

        self.detail = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.detail, style="Muted.TLabel", wraplength=px(1000),
                  justify="left").pack(anchor="w", pady=(px(8), 0))

    # ---- theming ---------------------------------------------------------
    def configure_tags(self, c):
        # Earliest-created tag has top priority in Tk, so "checked" comes first.
        self.tree.tag_configure("checked", background=c["checked"])
        self.tree.tag_configure("even", background=c["surface"])
        self.tree.tag_configure("odd", background=c["stripe"])
        self.tree.tag_configure("st_update", foreground=c["warn"])
        self.tree.tag_configure("st_ok", foreground=c["good"])
        self.tree.tag_configure("st_info", foreground=c["muted"])

    # ---- state -------------------------------------------------------------
    def set_enabled(self, enabled):
        self.enabled = enabled
        state = "normal" if enabled else "disabled"
        self.btn_check.configure(state=state)
        self.btn_all.configure(state=state)
        self._refresh_btn()

    def _refresh_btn(self):
        n = len(self.selected)
        self.btn_update.configure(text=f"Update selected ({n})",
                                  state="normal" if (n and self.enabled) else "disabled")

    def _show_empty(self, text):
        if text:
            self.empty.configure(text=text)
            self.empty.place(relx=0.5, rely=0.45, anchor="center")
            self.empty.lift()
        else:
            self.empty.place_forget()

    def _row_tags(self, iid):
        tags = []
        if iid in self.selected:
            tags.append("checked")
        tags.append(self.parity.get(iid, "even"))
        tags.append(self.STATUS_TAG.get(self.rows[iid]["status"], "st_info"))
        return tuple(tags)

    # ---- selection -----------------------------------------------------------
    def _toggle(self, iid):
        if not self.enabled or not self.rows[iid]["selectable"]:
            return
        self.selected ^= {iid}
        self.tree.set(iid, "sel", CHECKED if iid in self.selected else UNCHECKED)
        self.tree.item(iid, tags=self._row_tags(iid))
        self._refresh_btn()

    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        if iid:
            self._toggle(iid)

    def _on_space(self, _event):
        for iid in self.tree.selection():
            self._toggle(iid)
        return "break"

    def _on_select(self, _event):
        sel = self.tree.selection()
        self.detail.set(self.rows[sel[0]]["note"] if sel and sel[0] in self.rows else self.note)

    def select_all(self):
        if not self.enabled:
            return
        for iid, r in self.rows.items():
            if r["selectable"] and r["status"] == "update":
                self.selected.add(iid)
                self.tree.set(iid, "sel", CHECKED)
                self.tree.item(iid, tags=self._row_tags(iid))
        self._refresh_btn()

    def open_page(self):
        url = self.default_url
        sel = self.tree.selection()
        if sel and self.rows.get(sel[0], {}).get("url"):
            url = self.rows[sel[0]]["url"]
        if url and url.startswith("https://"):
            webbrowser.open(url)

    # ---- check ---------------------------------------------------------------
    def start_check(self):
        if self.app.busy:
            return
        self.app.set_nav_badge(self, "\u2026", "muted")
        self._show_empty(f"Checking {self.label}...")
        self.app._set_busy(True, f"Checking {self.label}... this can take a minute.")
        self.app.run_task(self._check_worker)

    def _check_worker(self):
        self.app.log(f"Checking {self.label}...")
        try:
            rows, note = self.checker()
            err = None
        except Exception as e:
            rows, note, err = [], "", str(e)
        if err:
            self.app.log(f"ERROR: {self.label} check failed: {err}")
        self.app.ui(lambda: self._check_done(rows, note, err))

    def _check_done(self, rows, note, err):
        self.checked = True
        self.tree.delete(*self.tree.get_children())
        self.rows.clear()
        self.selected.clear()
        self.parity.clear()
        self.note = note
        self.detail.set(note)
        for n, r in enumerate(rows):
            iid = f"r{n}"
            self.rows[iid] = r
            self.parity[iid] = "odd" if n % 2 else "even"
            self.tree.insert("", "end", iid=iid, tags=self._row_tags(iid), values=(
                UNCHECKED if r["selectable"] else "", r["name"], r["id"] or "-", r["installed"],
                r["latest"], self.STATUS_TEXT.get(r["status"], r["status"])))
        n_up = sum(1 for r in rows if r["status"] == "update")
        self.app.dash_record("pkg:" + self.label, updates=n_up, items=len(rows), err=bool(err))
        self.app.set_nav_badge(self, "!" if err else str(n_up) if n_up else "\u2713" if rows else None,
                               "bad" if err else "warn" if n_up else "good")
        if err:
            self._show_empty("Couldn't check:\n" + err[:300])
            msg = f"{self.label}: check failed - see log."
        elif not rows:
            self._show_empty(note or "Nothing found.")
            msg = f"{self.label}: nothing to show."
        else:
            self._show_empty("")
            msg = (f"{self.label}: {n_up} update(s) available." if n_up
                   else f"{self.label}: everything listed is up to date.")
            self.app.log(msg)
        self.app._set_busy(False, msg, ok=not err)

    # ---- update ----------------------------------------------------------------
    def start_update(self):
        app = self.app
        if app.busy:
            return
        chosen = [self.rows[i] for i in self.rows if i in self.selected]
        if not chosen:
            return
        names = "\n".join("  - " + r["name"] for r in chosen[:15])
        if len(chosen) > 15:
            names += f"\n  ...and {len(chosen) - 15} more"
        n_pip = sum(1 for r in chosen if r.get("cmd"))
        how = ("with winget" if not n_pip
               else "with pip" if n_pip == len(chosen) else "with winget and pip")
        pip_note = ("pip rows run 'python -m pip install --upgrade pip' for that Python.\n\n"
                    if n_pip else "")
        if not messagebox.askyesno(
            "Confirm update",
            f"Update {len(chosen)} item(s) {how}?\n\n{names}\n\n{pip_note}"
            "Installers run silently and may ask for approval. Some programs must be closed "
            "first, and a restart can be needed afterwards.",
            parent=app,
        ):
            return
        app._set_busy(True, "Updating... do not shut down the PC.")
        app.run_task(self._update_worker, (chosen,), critical=True)

    def _update_worker(self, items):
        app = self.app
        # winget updates first and pip last: a Python update can bring back its bundled pip.
        items = sorted(items, key=lambda r: bool(r.get("cmd")))
        if any(not r.get("cmd") for r in items) and not winget_available():
            app.log("ERROR: winget was not found. Install 'App Installer' from the Microsoft Store.")
            app.ui(lambda: app._set_busy(False, "winget not found.", ok=False))
            app.ui(lambda: messagebox.showerror(
                "winget not found",
                "Updating needs winget (Windows Package Manager).\n"
                "Install 'App Installer' from the Microsoft Store, or use 'Open download page'.",
                parent=app))
            return
        ok = failed = 0
        total = len(items)
        for i, r in enumerate(items):
            app.progress_to(i / total, (i + 0.9) / total, 0.5)   # one slice per program
            app.log(f"Updating {r['name']} ({r['id']})...")
            own_cmd = bool(r.get("cmd"))
            try:
                rc = u32(stream_command(r["cmd"], app.log) if own_cmd
                         else run_winget_upgrade(r["id"], app.log))
            except Exception as e:
                rc = None
                app.log(f"ERROR: {e}")
            if rc in ((0,) if own_cmd else (0, WINGET_NO_UPGRADE)):
                ok += 1
                app.log(f"[OK]     {r['name']}")
                add_history(f"Updated {r['name']}" + (f" to {r['latest']}" if r.get("latest") not in (None, "", "-") else ""),
                            f"from {r['installed']}" if r.get("installed") not in (None, "", "-") else "", "update")
            else:
                failed += 1
                code = f"{rc:#010x}" if rc is not None else "error"
                if own_cmd:
                    app.log(f"[FAILED] {r['name']} (exit code {code}). See the pip messages above.")
                else:
                    app.log(f"[FAILED] {r['name']} (winget code {code}). If winget can't match "
                            "this install, use 'Open download page' instead.")
        app.log(f"Done: {ok} succeeded, {failed} failed.")
        app.ui(lambda: self._update_done(ok, failed))

    def _update_done(self, ok, failed):
        self.app._set_busy(False, f"Finished: {ok} updated, {failed} failed.", ok=(failed == 0))
        messagebox.showinfo("Update finished", f"{ok} updated, {failed} failed.\n\n"
                            "A restart may be needed for some changes.", parent=self.app)
        self.start_check()


JUNK_CATS = {                          # finding category -> (name shown, colour)
    "Cache / temp": ("Caches and temp", "#1D9E75"),
    "Recycle Bin": ("Recycle Bin", "#8A8A84"),
    "Old installer": ("Old installers", "#7F77DD"),
    "Leftover folder": ("Leftover folders", "#D85A30"),
    "Large unused file": ("Large unused files", "#D4537E"),
    "Duplicate": ("Duplicates", "#378ADD"),
}


def fmt_disk(n):
    """Bytes as a short, readable size: 940 MB, 1.8 GB, 12 GB."""
    for unit, div in (("TB", 1024 ** 4), ("GB", 1024 ** 3), ("MB", 1024 ** 2), ("KB", 1024)):
        if n >= div:
            v = n / div
            return f"{v:.1f} {unit}" if v < 100 else f"{v:,.0f} {unit}"
    return f"{n} B"


class _Choices:
    """Stands in for a ttk.Notebook so SegmentedTabs can drive a plain set of choices
    (the Junk page's All / Safe / Review filter). on_change(index) runs when one is picked."""

    def __init__(self, labels, on_change):
        self.ids = [f"c{i}" for i in range(len(labels))]
        self.labels, self.cur = dict(zip(self.ids, labels)), self.ids[0]
        self.on_change, self._cbs = on_change, []

    def tabs(self):
        return list(self.ids)

    def tab(self, t, _option):
        return self.labels[t]

    def index(self, t):
        return self.ids.index(t)

    def select(self, t=None):
        if t is None:
            return self.cur
        if t != self.cur:
            self.cur = t
            self.on_change(self.index(t))
            for cb in self._cbs:
                cb(None)

    def bind(self, _seq, fn, add=None):
        self._cbs.append(fn)


def draw_cat_glyph(cv, cat, cx, cy, col, bg, px):
    """Small line icon for a junk category."""
    lw = max(1, round(px(1.6)))
    if cat == "Cache / temp":                                     # lightning bolt
        cv.create_polygon(cx + px(1.5), cy - px(8), cx - px(5), cy + px(1), cx - px(0.5), cy + px(1),
                          cx - px(1.5), cy + px(8), cx + px(5), cy - px(1), cx + px(0.5), cy - px(1),
                          fill=col, outline=col)
    elif cat == "Recycle Bin":                                    # bin
        cv.create_line(cx - px(7), cy - px(5), cx + px(7), cy - px(5), fill=col, width=lw, capstyle="round")
        cv.create_line(cx - px(2), cy - px(5), cx - px(2), cy - px(7.5), cx + px(2), cy - px(7.5),
                       cx + px(2), cy - px(5), fill=col, width=lw)
        cv.create_polygon(cx - px(5.5), cy - px(3), cx + px(5.5), cy - px(3), cx + px(4.5), cy + px(8),
                          cx - px(4.5), cy + px(8), fill=bg, outline=col, width=lw)
    elif cat == "Old installer":                                  # box with an arrow into it
        round_rect(cv, cx - px(7), cy - px(2), cx + px(7), cy + px(8), px(2), fill=bg, outline=col, width=lw)
        cv.create_line(cx, cy - px(9), cx, cy + px(3), fill=col, width=lw, capstyle="round")
        cv.create_line(cx - px(3.5), cy - px(0.5), cx, cy + px(3), cx + px(3.5), cy - px(0.5), fill=col,
                       width=lw, capstyle="round", joinstyle="round")
    elif cat == "Leftover folder":                                # folder
        cv.create_polygon(cx - px(8), cy - px(6), cx - px(3), cy - px(6), cx - px(1), cy - px(4),
                          cx + px(8), cy - px(4), cx + px(8), cy + px(6), cx - px(8), cy + px(6),
                          fill=bg, outline=col, width=lw, joinstyle="round")
    elif cat == "Large unused file":                              # page with a folded corner
        cv.create_polygon(cx - px(6), cy - px(8), cx + px(2), cy - px(8), cx + px(6), cy - px(4),
                          cx + px(6), cy + px(8), cx - px(6), cy + px(8), fill=bg, outline=col, width=lw,
                          joinstyle="round")
        cv.create_line(cx + px(2), cy - px(8), cx + px(2), cy - px(4), cx + px(6), cy - px(4), fill=col, width=lw)
    else:                                                         # duplicates: two pages
        round_rect(cv, cx - px(3), cy - px(8), cx + px(7), cy + px(4), px(2), fill=bg, outline=col, width=lw)
        round_rect(cv, cx - px(7), cy - px(4), cx + px(3), cy + px(8), px(2), fill=bg, outline=col, width=lw)


class JunkBar(tk.Canvas):
    """Where the space goes: one bar split by category (a pill per category) and a legend."""

    def __init__(self, parent, px):
        super().__init__(parent, height=px(44), highlightthickness=0, bd=0)
        self.px, self.c, self.parts = px, None, []
        self.font = tkfont.Font(root=self, family=FONT, size=9)
        self.bind("<Configure>", lambda _e: self._draw())

    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["bg"])
        self._draw()

    def show(self, parts):
        """parts: [(category, bytes)] in display order."""
        self.parts = [(cat, n) for cat, n in parts if n > 0]
        self._draw()

    def _draw(self):
        self.delete("all")
        c, px = self.c, self.px
        w = self.winfo_width()
        if not c or w < 40:
            return
        bh, gap = px(10), px(3)
        total = sum(n for _c, n in self.parts)
        if not total:
            round_rect(self, 0, 0, w, bh, bh / 2, fill=blend(c["bg"], c["text"], 0.08), outline="")
        else:
            room = w - gap * (len(self.parts) - 1)
            widths = [max(px(8), room * n / total) for _c, n in self.parts]
            scale = room / sum(widths)
            x = 0
            for (cat, _n), wd in zip(self.parts, widths):
                wd *= scale
                round_rect(self, x, 0, x + wd, bh, bh / 2, fill=JUNK_CATS.get(cat, ("", c["muted"]))[1],
                           outline="")
                x += wd + gap
        x, y = 0, bh + px(18)                                     # legend, wrapping when needed
        for cat, n in self.parts:
            text = f"{JUNK_CATS.get(cat, (cat,))[0]}  {fmt_disk(n)}"
            iw = px(14) + self.font.measure(text) + px(20)
            if x and x + iw > w:
                x, y = 0, y + px(22)
            r = px(4)
            self.create_oval(x, y - r, x + 2 * r, y + r, fill=JUNK_CATS.get(cat, ("", c["muted"]))[1], outline="")
            self.create_text(x + px(14), y, text=text, anchor="w", font=self.font, fill=c["muted"])
            x += iw
        h = int(y + px(12))
        if int(float(self.cget("height"))) != h:
            self.configure(height=h)


class JunkList(tk.Canvas):
    """The Junk page's findings, grouped by category. A row has a round tick (is it in the
    cleanup plan?), the name over its path, a Safe / Review pill and the size; clicking the
    row (not the tick) opens it to show why it was flagged and a Show in Explorer link."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, takefocus=1)
        self.tab, self.px = tab, tab.app.px
        px = self.px
        self.c = None
        self.filter, self.sort = "all", "size"
        self.closed, self.opened = set(), set()             # folded categories / opened item ids
        self.lines, self.ys, self.total, self._laid_w = [], [], 0, 0
        self.mode, self.empty = "empty", ("search", "", "")
        self.top, self.hover, self.phase, self._job, self._hits = 0, None, 0.0, None, []
        self.group_h, self.row_h = px(48), px(58)
        self.f_group = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_name = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=9)
        self.f_pill = tkfont.Font(root=self, family=HEAD, size=8, weight="bold")
        self.f_title = tkfont.Font(root=self, family=HEAD, size=12, weight="bold")
        self.f_body = tkfont.Font(root=self, family=FONT, size=10)
        self.bind("<Configure>", self._on_resize)
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<MouseWheel>", self._on_wheel)

    # shared with DriverList, which is defined further down the file: looked up when called
    _fit = staticmethod(lambda text, font, maxw: DriverList._fit(text, font, maxw))

    def _skeleton(self, k, w):
        DriverList._skeleton(self, k, w)

    def _empty_state(self, w, h):
        DriverList._empty_state(self, w, h)

    # ---- content -----------------------------------------------------------------
    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["surface"])
        self._draw()

    def set_empty(self, kind, title, body):
        self.mode, self.empty = "empty", (kind, title, body)
        self.rebuild()

    def set_loading(self):
        self.mode = "loading"
        self.rebuild()
        if self._job is None and windows_animations_on():
            self._job = start_pulse(self)

    def show_items(self):
        self.mode = "rows"
        self.rebuild()

    def _tick(self):
        self._job = None
        if self.mode != "loading":
            return
        self.phase += pulse_step(self, 350)
        self._draw()
        self._job = next_pulse(self)

    def _detail_h(self, it, w):
        lines = max(1, math.ceil(self.f_sub.measure(self._why(it)) / max(50, w - self.px(130))))
        return self.px(16) + lines * self.f_sub.metrics("linespace") + self.px(34)

    @staticmethod
    def _why(it):
        r = it.get("reason") or ""
        return (r[:1].upper() + r[1:]).rstrip(".") + "."

    def rebuild(self, keep_top=False):
        """Work out the lines to show: category headers, rows of open categories, and the
        'why' panel under each opened row."""
        w = max(200, self.winfo_width())
        self._laid_w = w
        items = self.tab.items if self.mode == "rows" else []
        if self.filter != "all":
            items = [i for i in items if (i["verdict"] == "safe") == (self.filter == "safe")]
        by_cat = {}
        for it in items:
            by_cat.setdefault(it["cat"], []).append(it)
        lines = []
        for cat in sorted(by_cat, key=lambda k: JUNK_CAT_ORDER.get(k, 9)):
            rows = by_cat[cat]
            rows.sort(key=(lambda i: -i["size"]) if self.sort == "size" else (lambda i: i["name"].lower()))
            opened = cat not in self.closed
            lines.append(("group", cat, rows, opened))
            if opened:
                for it in rows:
                    lines.append(("row", it, None, None))
                    if it["id"] in self.opened:
                        lines.append(("detail", it, self._detail_h(it, w), None))
        heights = {"group": self.group_h, "row": self.row_h}
        self.lines, self.ys, y = lines, [], 0
        for ln in lines:
            self.ys.append(y)
            y += ln[2] if ln[0] == "detail" else heights[ln[0]]
        self.total = y
        if not keep_top:
            self.top = 0
        self._draw()

    # ---- drawing ------------------------------------------------------------------
    def _draw(self):
        self.delete("all")
        self._hits = []
        c = self.c
        w, h = self.winfo_width(), self.winfo_height()
        if not c or w < 40 or h < 40:
            return
        if self.mode == "loading":
            for k in range(max(1, min(5, h // self.row_h))):
                self._skeleton(k, w)
            return
        if self.mode != "rows":
            self._empty_state(w, h)
            return
        if not self.lines:
            self.empty = (("check", "No junk found", "Your drives look tidy.") if not self.tab.items else
                          ("search", "Nothing in this view", "The filter above hides every finding."))
            self._empty_state(w, h)
            return
        self._clamp()
        first = max(0, bisect.bisect_right(self.ys, self.top) - 1)
        for i in range(first, len(self.lines)):
            y0 = self.ys[i] - self.top
            if y0 > h:
                break
            kind = self.lines[i][0]
            if kind == "group":
                self._group(i, y0, w)
            elif kind == "row":
                self._row(i, y0, w)
            else:
                self._detail(i, y0, w)
        self._thumb(w, h)

    def _group(self, i, y0, w):
        c, px = self.c, self.px
        _t, cat, rows, opened = self.lines[i]
        surf = c["surface"]
        y1 = y0 + self.group_h
        cy = (y0 + y1) / 2
        bg = blend(surf, c["text"], 0.04) if i == self.hover else surf
        if bg != surf:
            self.create_rectangle(0, y0, w, y1, fill=bg, outline="")
        if i:
            self.create_line(0, y0, w, y0, fill=blend(surf, c["border"], 0.7))
        x, a, lw = px(28), px(4), max(2, px(2))
        pts = ((x - a, cy - a / 2, x, cy + a / 2, x + a, cy - a / 2) if opened
               else (x - a / 2, cy - a, x + a / 2, cy, x - a / 2, cy + a))
        self.create_line(*pts, fill=c["muted"], width=lw, capstyle="round", joinstyle="round")
        name, col = JUNK_CATS.get(cat, (cat, c["muted"]))
        s, cx0 = px(30), px(46)
        chip = blend(bg, col, 0.18)
        round_rect(self, cx0, cy - s / 2, cx0 + s, cy + s / 2, px(9), fill=chip, outline="")
        draw_cat_glyph(self, cat, cx0 + s / 2, cy, col, chip, px)
        tx = cx0 + s + px(12)
        self.create_text(tx, cy, text=name, anchor="w", font=self.f_group, fill=c["text"])
        self.create_text(tx + self.f_group.measure(name) + px(10), cy, text=str(len(rows)), anchor="w",
                         font=self.f_sub, fill=c["muted"])
        self.create_text(w - px(24), cy, text=fmt_disk(sum(r["size"] for r in rows)), anchor="e",
                         font=self.f_group, fill=c["muted"])

    def _row(self, i, y0, w):
        c, px = self.c, self.px
        it = self.lines[i][1]
        surf = c["surface"]
        y1 = y0 + self.row_h
        cy = (y0 + y1) / 2
        ticked, opened = it["id"] in self.tab.ticked, it["id"] in self.opened
        if opened:
            bg = blend(surf, c["text"], 0.05)
        elif i == self.hover:
            bg = blend(surf, c["text"], 0.035)
        else:
            bg = surf
        if bg != surf:
            self.create_rectangle(0, y0, w, y1, fill=bg, outline="")
        nxt = self.lines[i + 1][0] if i + 1 < len(self.lines) else None
        if nxt == "row":
            self.create_line(px(60), y1 - 1, w - px(20), y1 - 1, fill=blend(surf, c["border"], 0.5))
        x, rr = px(30), px(9)                                     # tick: in the cleanup plan?
        dim = not self.tab.enabled
        if ticked:
            col = blend(surf, c["accent"], 0.5) if dim else c["accent"]
            self.create_oval(x - rr, cy - rr, x + rr, cy + rr, fill=col, outline=col)
            self.create_line(x - px(4), cy, x - px(1), cy + px(3), x + px(4.5), cy - px(3.5), fill="#ffffff",
                             width=max(2, px(2)), capstyle="round", joinstyle="round")
        else:
            self.create_oval(x - rr, cy - rr, x + rr, cy + rr, fill="",
                             outline=blend(surf, c["muted"], 0.6), width=max(1, px(1.5)))
        tx, right = px(60), w - px(24)
        room = right - px(170) - tx
        self.create_text(tx, cy - px(9), text=self._fit(it["name"], self.f_name, room), anchor="w",
                         font=self.f_name, fill=c["text"])
        self.create_text(tx, cy + px(11), text=self._middle(it["path"], self.f_sub, room), anchor="w",
                         font=self.f_sub, fill=c["muted"])
        safe = it["verdict"] == "safe"                            # Safe / Review pill, then size
        pcol = c["good"] if safe else c["warn"]
        text = "Safe" if safe else "Review"
        pw, ph = self.f_pill.measure(text) + px(18), px(22)
        px1 = right - px(86)
        round_rect(self, px1 - pw, cy - ph / 2, px1, cy + ph / 2, ph / 2, fill=blend(bg, pcol, 0.18), outline="")
        self.create_text(px1 - pw / 2, cy, text=text, font=self.f_pill, fill=pcol)
        self.create_text(right, cy, text=fmt_disk(it["size"]), anchor="e", font=self.f_sub, fill=c["text"])

    def _detail(self, i, y0, w):
        c, px = self.c, self.px
        it, hgt = self.lines[i][1], self.lines[i][2]
        bg = blend(c["surface"], c["text"], 0.05)
        self.create_rectangle(0, y0, w, y0 + hgt, fill=bg, outline="")
        tx = px(60)
        self.create_text(tx, y0 + px(4), text=self._why(it), anchor="nw", font=self.f_sub, fill=c["text"],
                         width=w - px(130))
        label = "Open the Recycle Bin" if it["kind"] == "recycle" else "Show in Explorer"
        ly = y0 + hgt - px(20)
        self.create_text(tx, ly, text=label, anchor="w", font=self.f_pill, fill=c["accent"])
        lw = self.f_pill.measure(label)
        self._hits.append((tx - px(4), ly - px(10), tx + lw + px(4), ly + px(10), "explore", it))
        if it["kind"] == "file" and it["cat"] in JUNK_RECYCLABLE:     # act on it: to the Recycle Bin
            rx = tx + lw + px(18)
            self.create_text(rx - px(9), ly, text="·", anchor="center", font=self.f_sub, fill=c["muted"])
            rlabel = "Send to Recycle Bin"
            self.create_text(rx, ly, text=rlabel, anchor="w", font=self.f_pill, fill=c["accent"])
            rw = self.f_pill.measure(rlabel)
            self._hits.append((rx - px(4), ly - px(10), rx + rw + px(4), ly + px(10), "recycle", it))
            lw += rw + px(18)
        if it.get("where") and it["where"] not in (it["name"], "duplicate"):
            self.create_text(tx + lw + px(16), ly, text="·  " + it["where"], anchor="w",
                             font=self.f_sub, fill=c["muted"])
        self.create_line(0, y0 + hgt - 1, w, y0 + hgt - 1, fill=blend(c["surface"], c["border"], 0.5))

    @staticmethod
    def _middle(text, font, maxw):
        """text with its middle cut out to fit maxw (paths keep their start and end)."""
        if maxw <= 0 or font.measure(text) <= maxw:
            return text
        keep = len(text)
        while keep > 8:
            keep -= max(1, keep // 12)
            head, tail = text[:keep // 2], text[len(text) - keep // 2:]
            out = head + "…" + tail
            if font.measure(out) <= maxw:
                return out
        return DriverList._fit(text, font, maxw)

    def _thumb(self, w, h):
        if self.total <= h or h < 20:
            return
        px = self.px
        th = max(px(28), h * h / self.total)
        y0 = px(4) + (h - px(8) - th) * (self.top / (self.total - h))
        self.create_line(w - px(6), y0, w - px(6), y0 + th, width=max(3, px(4)), capstyle="round",
                         fill=blend(self.c["surface"], self.c["text"], 0.18))

    # ---- input --------------------------------------------------------------------
    def _on_resize(self, _e):
        if self.mode == "rows" and abs(self.winfo_width() - self._laid_w) > 4 and self.opened:
            self.rebuild(keep_top=True)          # opened rows' text wraps differently now
        else:
            self._draw()

    def _clamp(self):
        self.top = min(max(0, self.top), max(0, self.total - self.winfo_height()))

    def _line_at(self, y):
        if self.mode != "rows" or not self.lines or y + self.top >= self.total:
            return None
        i = bisect.bisect_right(self.ys, y + self.top) - 1
        return i if 0 <= i < len(self.lines) else None

    def _hit(self, x, y):
        return next(((a, it) for x0, y0, x1, y1, a, it in self._hits if x0 <= x <= x1 and y0 <= y <= y1),
                    (None, None))

    def _on_motion(self, e):
        i = self._line_at(e.y)
        action, _it = self._hit(e.x, e.y)
        clickable = action or (i is not None and self.lines[i][0] in ("group", "row"))
        self.configure(cursor="hand2" if clickable else "")
        if i != self.hover:
            self.hover = i
            self._draw()

    def _on_leave(self, _e):
        if self.hover is not None:
            self.hover = None
            self._draw()

    def _on_click(self, e):
        self.focus_set()
        action, it = self._hit(e.x, e.y)
        if action == "explore":
            self.tab.open_item(it)
            return
        if action == "recycle":
            self.tab.recycle_item(it)
            return
        i = self._line_at(e.y)
        if i is None:
            return
        kind, what = self.lines[i][0], self.lines[i][1]
        if kind == "group":
            self.closed ^= {what}
            self.rebuild(keep_top=True)
        elif kind == "row":
            if e.x < self.px(52):                                 # the tick
                self.tab.toggle(what["id"])
            else:
                self.opened ^= {what["id"]}
                self.rebuild(keep_top=True)

    def _on_wheel(self, e):
        if self.mode != "rows":
            return
        self.top -= (e.delta / 120) * self.row_h * 1.5
        self._clamp()
        self.hover = self._line_at(e.y)
        self._draw()


class JunkTab(ttk.Frame):
    """Junk finder. A status card on top, a bar showing where the space goes, a Safe / Review
    filter, the findings grouped by category, and a cleanup-plan bar. The scan only reads; the
    plan is text for the user to act on. The one change it can make: a single flagged file (a
    large unused file, a duplicate copy, an old installer) sent to the Recycle Bin, after asking."""

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(6), 0, 0))
        self.app, self.enabled, self.scanning, self.scanned = app, True, False, False
        self.items, self.by_id, self.ticked = [], {}, set()
        self.cancel = threading.Event()
        self.err, self.stats, self.at, self.progress_text = None, {}, None, ""
        self.all_drives = junk_fixed_drives()
        saved = [d for d in (app.settings.get("junk_drives") or []) if d in self.all_drives]
        self.drives = saved or list(self.all_drives)
        self._preview = None

        # status card
        hero = tk.Frame(self, highlightthickness=1, bd=0)
        hero.pack(fill="x", pady=(0, px(14)))
        app._cards.append(hero)
        hin = ttk.Frame(hero, style="Card.TFrame", padding=(px(18), px(16), px(18), px(16)))
        hin.pack(fill="both", expand=True)
        self.hero_icon = StatusIcon(hin, px)
        self.hero_icon.pack(side="left")
        htext = ttk.Frame(hin, style="Card.TFrame")
        htext.pack(side="left", fill="x", expand=True, padx=(px(16), px(12)))
        self.hero_title = ttk.Label(htext, text="", style="HeroTitle.TLabel")
        self.hero_title.pack(anchor="w")
        self.hero_sub = ttk.Label(htext, text="", style="CardSub.TLabel")
        self.hero_sub.pack(anchor="w", pady=(px(2), 0))
        btns = ttk.Frame(hin, style="Card.TFrame")
        btns.pack(side="right")
        self.btn_scan = GradientButton(btns, text="Scan now", style="Accent.TButton", command=self.start_scan)
        self.btn_drives = GradientButton(btns, text="All drives", command=self._drives_menu)
        self.btn_stop = GradientButton(btns, text="Stop", command=self.stop_scan)
        self.btn_scan.pack(side="right")
        self.btn_drives.pack(side="right", padx=(0, px(10)))

        # where the space goes
        self.bar = JunkBar(self, px)
        # filter + sort
        self.frow = ttk.Frame(self, style="App.TFrame")
        self.seg = SegmentedTabs(self.frow, _Choices(["All", "Safe to remove", "Review first"],
                                                     self._on_filter), px)
        self.seg.pack(side="left")
        self.sort_lbl = ttk.Label(self.frow, text="Largest first ▾", style="Link.TLabel", cursor="hand2")
        self.sort_lbl.pack(side="right")
        self.sort_lbl.bind("<Button-1>", self._sort_menu)

        # cleanup plan bar (packed before the list so it always keeps its room)
        self.plan = tk.Frame(self, highlightthickness=1, bd=0)
        app._cards.append(self.plan)
        pin = ttk.Frame(self.plan, style="Card.TFrame", padding=(px(18), px(12), px(14), px(12)))
        pin.pack(fill="both", expand=True)
        ptext = ttk.Frame(pin, style="Card.TFrame")
        ptext.pack(side="left", fill="x", expand=True)
        self.plan_title = ttk.Label(ptext, text="", style="CardStrong.TLabel")
        self.plan_title.pack(anchor="w")
        prow = ttk.Frame(ptext, style="Card.TFrame")
        prow.pack(anchor="w", pady=(px(2), 0))
        ttk.Label(prow, text="Nothing is deleted. The plan lists what to remove, step by step.",
                  style="CardSub.TLabel").pack(side="left")
        prev = ttk.Label(prow, text="Preview the plan", style="CardLink.TLabel", cursor="hand2")
        prev.pack(side="left", padx=(px(10), 0))
        prev.bind("<Button-1>", lambda _e: self.preview_plan())
        pbtns = ttk.Frame(pin, style="Card.TFrame")
        pbtns.pack(side="right")
        self.btn_save = GradientButton(pbtns, text="Save plan…", style="Accent.TButton", command=self.save_plan)
        self.btn_save.pack(side="right")
        self.btn_copy = GradientButton(pbtns, text="Copy plan", command=self.copy_plan)
        self.btn_copy.pack(side="right", padx=(0, px(10)))

        # findings
        self.card = tk.Frame(self, highlightthickness=1, bd=0)
        app._cards.append(self.card)
        self.list = JunkList(self.card, self)
        self.list.pack(fill="both", expand=True, padx=1, pady=1)
        # The results panel (as in the mockup) in place of the status card, bar, filter, list
        # and plan bar: those are still built (the tab's code keeps them current) but not shown.
        self.sel_key = None
        hero.pack_forget()
        self.panel = ResultsPanel(self, app, self, "Deep scan", [("Quick clean", "broom", None), ("Deep scan", "search", None)],
                                  placeholder="Search findings")
        self.panel.head.active = 1
        self.panel.pack(fill="both", expand=True)
        self.list.set_empty("search", "No scan yet", "The scan only reads. It never deletes or moves anything.")
        self._render()

    # ---- theming / state ---------------------------------------------------
    def configure_tags(self, c):
        """Theme colours (called by the app's apply_theme)."""
        self.panel.apply_colors(c)
        self.bar.set_colors(c)
        self.seg.set_colors(c)
        self.list.set_colors(c)
        if self._preview is not None:
            self._preview_colors(c)
        self._render()

    def set_enabled(self, enabled):
        self.enabled = enabled
        state = "normal" if enabled else "disabled"
        self.btn_scan.configure(state=state)
        self.btn_drives.configure(state=state)
        self.btn_stop.configure(state="normal" if self.scanning and not self.cancel.is_set() else "disabled")
        self.list._draw()
        self._render_plan()

    def _drives_text(self):
        if set(self.drives) >= set(self.all_drives):
            return "all drives" if len(self.all_drives) > 1 else self.all_drives[0][:2]
        names = [d[:2] for d in self.drives]
        return names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1]

    def _render(self):
        """Status card, bar, filter and plan bar for the current state."""
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.app.px
        safe = [i for i in self.items if i["verdict"] == "safe"]
        unsure = [i for i in self.items if i["verdict"] != "safe"]
        total = sum(i["size"] for i in self.items)
        where = self._drives_text()
        if self.scanning:
            look = ("spin", c["accent"], "Looking for junk…",
                    self.progress_text or f"Reading {where}. Nothing is changed.")
        elif self.err:
            look = ("alert", c["bad"], "The scan didn't finish", self.err[:140])
        elif not self.scanned:
            look = ("search", c["accent"], "Find junk on your PC",
                    f"Checks caches, old installers, leftovers, big unused files and duplicates on {where}.")
        elif not self.items:
            look = ("check", c["good"], "No junk found",
                    f"Your drives look tidy · scanned {dash_ago(self.at)}")
        else:
            stopped = " · stopped early" if self.stats.get("cancelled") else ""
            look = ("trash", c["warn"], f"{fmt_disk(total)} of junk found",
                    f"{fmt_disk(sum(i['size'] for i in safe))} safe to remove · "
                    f"{fmt_disk(sum(i['size'] for i in unsure))} to review · "
                    f"scanned {dash_ago(self.at)}{stopped}")
        kind, col, title, sub = look
        self.hero_icon.show(kind, col, c["surface"])
        self.hero_title.configure(text=title)
        self.hero_sub.configure(text=sub)
        self.btn_drives.configure(text=where[:1].upper() + where[1:])
        if self.scanning:
            self.btn_scan.pack_forget()
            if not self.btn_stop.winfo_manager():
                self.btn_stop.pack(side="right", before=self.btn_drives)
        else:
            self.btn_stop.pack_forget()
            if not self.btn_scan.winfo_manager():
                self.btn_scan.pack(side="right", before=self.btn_drives)
            fresh = not self.scanned or self.err
            self.btn_scan.configure(text="Scan now" if not self.scanned else "Try again" if self.err else "Rescan",
                                    style="Accent.TButton" if fresh else "TButton")
        # (the bar, filter, list and plan bar aren't shown: the results panel has all of it)
        show = bool(self.items)
        self.bar.show([(cat, sum(i["size"] for i in self.items if i["cat"] == cat)) for cat in JUNK_CATS])
        self.seg.set_count(0, str(len(self.items)) if show else "")
        self.seg.set_count(1, str(len(safe)) if show else "")
        self.seg.set_count(2, str(len(unsure)) if show else "")
        self._render_plan()
        if getattr(self, "_job", None):
            self.after_cancel(typing.cast(str, self._job))
        self._job = self.after(60000, self._render) if self.scanned and not self.scanning else None

    def _render_plan(self):
        chosen = [i for i in self.items if i["id"] in self.ticked]
        self.plan_title.configure(text=f"{len(chosen)} item{'s' if len(chosen) != 1 else ''} in your cleanup "
                                       f"plan · {fmt_disk(sum(i['size'] for i in chosen))}")
        state = "normal" if self.items and self.enabled else "disabled"
        self.btn_copy.configure(state=state)
        self.btn_save.configure(state=state)
        if self.sel_key and self.sel_key not in self.by_id:
            self.sel_key = None
        self.panel.refresh()

    # ---- the results panel's questions (see ResultsPanel) ---------------------------------------
    CAT_ICONS = {"Cache / temp": "broom", "Recycle Bin": "trash", "Old installer": "box", "Leftover folder": "folder",
                 "Large unused file": "file", "Duplicate": "copy"}

    def rp_groups(self):
        out = []
        for cat, (name, _col) in JUNK_CATS.items():
            mem = sorted((i for i in self.items if i["cat"] == cat), key=lambda i: -i["size"])
            if not mem:
                continue
            k = sum(1 for i in mem if i["id"] in self.ticked)
            rows = [{"key": i["id"], "title": i.get("name") or os.path.basename(i["path"]) or i["path"],
                     "sub": ("Safe to remove" if i["verdict"] == "safe" else "Review first") + " \u00b7 " + i["path"],
                     "right": fmt_disk(i["size"]), "tick": "on" if i["id"] in self.ticked else "off"} for i in mem]
            out.append({"key": cat, "name": name, "icon": self.CAT_ICONS.get(cat, "folder"),
                        "count": f"{len(mem)} \u00b7 {fmt_disk(sum(i['size'] for i in mem))}",
                        "tick": "on" if k == len(mem) else "part" if k else "off", "rows": rows})
        return out

    def rp_all(self):
        if self.scanning:
            return None, self.progress_text or "Looking for junk\u2026"
        if not self.items:
            return None, "No scan yet" if not self.scanned else "No junk found"
        n, k = len(self.items), len(self.ticked & set(self.by_id))
        return ("on" if k == n else "part" if k else "off"), "Select all"

    def rp_selected(self):
        return self.sel_key

    def rp_tick(self, key):
        self.toggle(key)

    def rp_tick_group(self, gkey):
        if not self.enabled:
            return
        ids = {i["id"] for i in self.items if i["cat"] == gkey}
        if ids <= self.ticked:
            self.ticked -= ids
        else:
            self.ticked |= ids
        self.list._draw()
        self._render_plan()

    def rp_tick_all(self):
        if not self.enabled:
            return
        ids = set(self.by_id)
        self.ticked = set() if ids <= self.ticked else ids
        self.list._draw()
        self._render_plan()

    def rp_switch(self, key):
        pass

    def rp_select(self, key):
        self.sel_key = None if key == self.sel_key else key
        self.panel.refresh()

    def rp_rescan(self):
        self.start_scan()

    def rp_busy(self):
        return self.scanning or not self.enabled or self.app.busy

    def rp_empty(self):
        if self.scanning:
            return "Looking for junk\u2026 findings show up here as they are found."
        if self.err:
            return f"The scan didn't finish: {self.err[:120]}"
        return "No junk found. Your drives look tidy." if self.scanned else \
            "Press Scan to look for junk. The scan only reads."

    def rp_detail(self):
        it = self.by_id.get(self.sel_key or "")
        if it is None:
            return None
        safe = it["verdict"] == "safe"
        kv = [("Kind", JUNK_CATS.get(it["cat"], (it["cat"],))[0]), ("Size", fmt_disk(it["size"])),
              ("Files", f"{it.get('files', 1):,}"), ("Location", it["path"])]
        btns = [("Remove from the plan" if it["id"] in self.ticked else "Add to the plan",
                 "x" if it["id"] in self.ticked else "tick", lambda: self.toggle(it["id"])),
                ("Open the Recycle Bin" if it["kind"] == "recycle" else "Show in Explorer", "folder",
                 lambda: self.open_item(it))]
        if it["kind"] == "file" and it["cat"] in JUNK_RECYCLABLE:
            btns.append(("Send to Recycle Bin", "trash", lambda: self.recycle_item(it)))
        return {"icon": self.CAT_ICONS.get(it["cat"], "folder"), "title": it.get("name") or it["path"],
                "sub": JUNK_CATS.get(it["cat"], (it["cat"],))[0],
                "tag": ("Safe to remove", "good") if safe else ("Review first", "warn"),
                "text": it.get("reason") or "", "kv": kv, "buttons": btns}

    def rp_intro(self):
        where = self._drives_text()
        chosen = [i for i in self.items if i["id"] in self.ticked]
        if self.items:
            return ("search", f"{fmt_disk(sum(i['size'] for i in self.items))} of junk found",
                    f"{len(chosen)} item{'s' if len(chosen) != 1 else ''} in your cleanup plan "
                    f"({fmt_disk(sum(i['size'] for i in chosen))}). Click a finding to see why it was flagged.",
                    "Nothing is deleted: the plan lists what to remove, step by step. Single files can go to "
                    "the Recycle Bin from here.")
        return ("search", "Find junk on your PC",
                f"Checks caches, old installers, leftovers, big unused files and duplicates on {where}.",
                "The scan only reads. It never deletes or moves anything.")

    def rp_intro_buttons(self):
        b = [("Drives: " + self._drives_text(), "disk", self._drives_menu_here)]
        if self.items:
            b.append(("Preview the plan", "eye", self.preview_plan))
        return b

    def _drives_menu_here(self):
        """The drive picker, opened where the pointer is (its old button isn't shown)."""
        if not self.enabled:
            return
        m = tk.Menu(self, tearoff=0)
        self._drive_vars = {}
        for d in self.all_drives:
            v = tk.BooleanVar(value=d in self.drives)
            self._drive_vars[d] = v
            m.add_checkbutton(label=f"Drive {d[:2]}", variable=v, command=lambda dd=d: self._pick_drive(dd))
        m.add_separator()
        m.add_command(label="All drives", command=lambda: self._set_drives(list(self.all_drives)))
        m.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def rp_footer(self):
        chosen = [i for i in self.items if i["id"] in self.ticked]
        ready = self.enabled and not self.app.busy
        if self.scanning:
            return (self.progress_text or "Looking for junk\u2026", "", ("Stop", True), ("Save plan\u2026", False))
        return ("Nothing is deleted. The plan lists what to remove.",
                f"{fmt_disk(sum(i['size'] for i in chosen))} in plan" if self.items else "",
                ("Scan again" if self.scanned else "Scan", ready),
                ("Save plan\u2026", bool(ready and self.items)))

    def rp_secondary(self):
        if self.scanning:
            self.stop_scan()
        else:
            self.start_scan()

    def rp_primary(self):
        self.save_plan()

    def rp_tab(self, i):
        if i == 0:
            self.panel.head.set_tabs(active=1)               # this panel stays on Deep scan
            page = getattr(self.app, "cleanup", None)
            if page is not None:
                page.show(page.cleaner)
                page.cleaner.head.slide_from(1, 0)
                page.cleaner.cats.enter()

    # ---- filter / sort / ticks -----------------------------------------------
    def _on_filter(self, index):
        self.list.filter = ("all", "safe", "unsure")[index]
        self.list.rebuild()

    def _sort_menu(self, e):
        m = tk.Menu(self, tearoff=0)
        for key, label in (("size", "Largest first"), ("name", "Name (A to Z)")):
            m.add_command(label=label, command=lambda k=key, t=label: self._set_sort(k, t))
        m.tk_popup(e.x_root, e.y_root)

    def _set_sort(self, key, label):
        self.list.sort = key
        self.sort_lbl.configure(text=label + " ▾")
        self.list.rebuild()

    def toggle(self, iid):
        if not self.enabled or iid not in self.by_id:
            return
        self.ticked ^= {iid}
        self.list._draw()
        self._render_plan()

    # ---- drives -------------------------------------------------------------
    def _drives_menu(self):
        if not self.enabled:
            return
        m = tk.Menu(self, tearoff=0)
        self._drive_vars = {}
        for d in self.all_drives:
            v = tk.BooleanVar(value=d in self.drives)
            self._drive_vars[d] = v
            m.add_checkbutton(label=f"Drive {d[:2]}", variable=v, command=lambda dd=d: self._pick_drive(dd))
        m.add_separator()
        m.add_command(label="All drives", command=lambda: self._set_drives(list(self.all_drives)))
        b = self.btn_drives
        m.tk_popup(b.winfo_rootx(), b.winfo_rooty() + b.winfo_height())

    def _pick_drive(self, d):
        chosen = [x for x in self.all_drives if self._drive_vars[x].get()]
        self._set_drives(chosen or [d])               # at least one drive stays chosen

    def _set_drives(self, drives):
        self.drives = drives
        self.app.settings["junk_drives"] = drives if set(drives) != set(self.all_drives) else []
        save_settings(self.app.settings)
        self._render()

    # ---- scan (read-only) ---------------------------------------------------
    def start_scan(self):
        if self.app.busy:
            return
        self.cancel.clear()
        self.scanning, self.err, self.progress_text = True, None, ""
        self.items, self.by_id, self.ticked = [], {}, set()
        self.list.opened.clear()
        self.list.set_loading()
        self.app.set_nav_badge(self, "…", "muted")
        self._render()
        self.app._set_busy(True, "Deep scan running (read-only)...")
        self.btn_stop.configure(state="normal")
        self.app.run_task(self._scan_worker, (list(self.drives),))

    def stop_scan(self):
        self.cancel.set()
        self.btn_stop.configure(state="disabled")
        self.app.status.set("Stopping... showing what was found so far.")

    def _scan_worker(self, drives):
        app = self.app
        app.log("Deep scan started (read-only: nothing will be changed).")

        def progress(text, frac):
            app.ui(lambda: self._progress(text))
            if frac is not None:
                app.progress_to(frac, min(0.95, frac + 0.25), 0.15)

        def partial(found):
            app.ui(lambda: self._partial(found))
        try:
            try:
                progs = read_installed_programs()
            except Exception as exc:
                progs = []
                app.log(f"Note: could not read the installed program list ({exc}); "
                        "leftover checks are less reliable.")
            items, stats = scan_junk(junk_context(drives), progs, self.cancel, progress, partial=partial)
            err = None
        except Exception as exc:
            items, stats, err = [], {"files": 0, "cancelled": False}, str(exc)
            app.log(f"ERROR: deep scan failed: {exc}")
        app.ui(lambda: self._scan_done(items, stats, err))

    def _progress(self, text):
        self.progress_text = text
        self.app.status.set(text)
        if self.scanning:
            self.hero_sub.configure(text=text)
            self.panel.refresh()

    def _partial(self, found):
        """Findings so far, while the scan goes on: they show up category by category."""
        if not self.scanning:
            return
        new = [i for i in found if i["id"] not in self.by_id]
        self.items, self.by_id = found, {i["id"]: i for i in found}
        self.ticked |= {i["id"] for i in new if i["verdict"] == "safe"}     # safe items start ticked
        if found:
            self.list.mode = "rows"
            self.list.rebuild(keep_top=True)
        self._render()

    def _scan_done(self, items, stats, err):
        self.scanning, self.scanned = False, True
        self.items, self.stats, self.err, self.at = items, stats, err, time.time()
        old = self.by_id
        self.by_id = {i["id"]: i for i in items}
        self.ticked = ({i for i in self.ticked if i in self.by_id} |
                       {i["id"] for i in items if i["verdict"] == "safe" and i["id"] not in old})
        safe = sum(1 for i in items if i["verdict"] == "safe")
        self.app.dash_record("junk", items=len(items), bytes=sum(i.get("size", 0) for i in items), err=bool(err))
        self.app.set_nav_badge(self, "!" if err else str(len(items)) if items else "✓",
                               "bad" if err else "warn" if items else "good")
        if err:
            self.list.set_empty("alert", "The scan didn't finish", "The details are in the log. Try again.")
            msg = "Deep scan failed - see the details."
        else:
            if items:
                self.list.show_items()
            else:
                self.list.set_empty("check", "No junk found", "Your drives look tidy.")
            msg = (f"Deep scan {'stopped' if stats['cancelled'] else 'finished'}: {len(items)} items "
                   f"({safe} safe to remove, {len(items) - safe} to review). Nothing was changed.")
            self.app.log(msg)
        self._render()
        self.app._set_busy(False, msg, ok=not err)
        self.btn_stop.configure(state="disabled")

    # ---- plan / explorer helpers (none of these change any files) ---------------
    def plan_text(self):
        return build_cleanup_plan(self.items, self.ticked, ", ".join(d[:2] for d in self.drives))

    def copy_plan(self):
        self.clipboard_clear()
        self.clipboard_append(self.plan_text())
        self.app.status.set("Cleanup plan copied to the clipboard.")

    def save_plan(self):
        path = filedialog.asksaveasfilename(parent=self.app, title="Save cleanup plan", defaultextension=".txt",
                                            initialfile="cleanup_plan.txt", filetypes=[("Text file", "*.txt")])
        if not path:
            return
        try:
            # errors="replace": Windows allows file names that are not valid text (lone surrogates)
            with open(path, "w", encoding="utf-8", errors="replace") as fh:
                fh.write(self.plan_text() + "\n")
            self.app.status.set(f"Cleanup plan saved to {path}")
        except (OSError, ValueError) as exc:
            messagebox.showerror("Could not save", str(exc), parent=self.app)

    def preview_plan(self):
        """The plan's text in a small window of its own (read-only)."""
        if self._preview is not None:
            try:
                self._preview.destroy()
            except tk.TclError:
                pass
        px = self.app.px
        win = tk.Toplevel(self.app)
        win.title("Cleanup plan")
        win.geometry(f"{px(760)}x{px(560)}")
        win.transient(self.app)
        box = tk.Text(win, wrap="word", relief="flat", bd=0, highlightthickness=0, padx=px(18), pady=px(14),
                      font=("Consolas", 9))
        sb = ttk.Scrollbar(win, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        box.pack(fill="both", expand=True)
        box.insert("1.0", self.plan_text())
        box.configure(state="disabled")
        self._preview, self._preview_box = win, box
        win.bind("<Destroy>", lambda e: setattr(self, "_preview", None) if e.widget is win else None)
        win.bind("<Escape>", lambda _e: win.destroy())
        self._preview_colors(self.app.c)

    def _preview_colors(self, c):
        try:
            self._preview.configure(bg=c["surface"])
            self._preview_box.configure(bg=c["surface"], fg=c["text"], insertbackground=c["text"])
            set_titlebar_dark(self._preview, self.app.theme == "dark")
        except tk.TclError:
            pass

    def recycle_item(self, it):
        """Move one flagged file (a large unused file, a duplicate copy, an old installer) to the
        Recycle Bin, after asking. It can be restored from there."""
        app = self.app
        if app.busy or not self.enabled or it["id"] not in self.by_id:
            return
        if not os.path.isfile(it["path"]):
            app.status.set("That file isn't there any more.")
            return
        note = ("\n\nThe older copy it duplicates is kept." if it["cat"] == "Duplicate" else "")
        if not messagebox.askyesno(
                "Send to Recycle Bin",
                f"Move this file to the Recycle Bin?\n\n{it['name']}  ({fmt_disk(it['size'])})\n{it['path']}"
                f"{note}\n\nYou can restore it from the Recycle Bin.", parent=app):
            return
        try:
            recycle(it["path"])
        except OSError as exc:
            app.log(f"[FAILED] Couldn't move {it['path']} to the Recycle Bin: {exc}")
            messagebox.showerror("Send to Recycle Bin", f"Windows didn't move it:\n\n{exc}", parent=app)
            return
        app.log(f"[OK]     Moved to the Recycle Bin: {it['path']} ({fmt_disk(it['size'])})")
        add_history(f"Sent {it['name']} to the Recycle Bin", f"{it['path']}  ·  {fmt_disk(it['size'])}", "clean",
                    {"type": "recycle", "path": it["path"]})
        self.items = [i for i in self.items if i["id"] != it["id"]]
        self.by_id.pop(it["id"], None)
        self.ticked.discard(it["id"])
        self.list.opened.discard(it["id"])
        app.status.set(f"Moved {it['name']} to the Recycle Bin ({fmt_disk(it['size'])}).")
        self.list.rebuild(keep_top=True)
        self._render()

    def open_item(self, it):
        try:
            if it["kind"] == "recycle":
                subprocess.Popen(["explorer", "shell:RecycleBinFolder"])
            elif not os.path.exists(it["path"]):
                self.app.status.set("That item isn't there any more.")
            elif it["kind"] == "file":
                subprocess.Popen(["explorer", "/select,", it["path"]])
            else:
                subprocess.Popen(["explorer", it["path"]])
        except OSError:
            pass


class CleanupPage(ttk.Frame):
    """Cleanup, in two sections: Quick clean (the Cleaner: deletes only what you tick, after
    asking) and Deep scan (the Junk finder: writes a cleanup plan; single files can go to the
    Recycle Bin). A segmented
    control on top picks the section; the last one used opens next time."""

    HINTS = ("Clears temp files, browser data and the Recycle Bin. Deletes only what you tick, after asking.",
             "Looks deeper for clutter on your drives. Read-only: it writes a cleanup plan for you.")

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(6), 0, 0))
        self.app = app
        bar = ttk.Frame(self, style="App.TFrame")
        bar.pack(fill="x", pady=(0, px(4)))
        self.bar = bar
        self.nb = ttk.Notebook(self, style="Top.TNotebook")     # its own tabs are hidden
        self.seg = SegmentedTabs(bar, self.nb, px)
        self.seg.pack(side="left")
        self.hint = ttk.Label(bar, text="", style="Muted.TLabel")
        self.hint.pack(side="left", padx=(px(16), 0))
        self.nb.pack(fill="both", expand=True)
        self.cleaner = CleanerTab(app, self.nb)
        self.nb.add(self.cleaner, text="Quick clean")
        self.junk = JunkTab(app, self.nb)
        self.nb.add(self.junk, text="Deep scan")
        if app.settings.get("cleanup_section") == 1:
            self.nb.select(self.junk)
        self.nb.bind("<<NotebookTabChanged>>", lambda _e: self._on_section(), add="+")
        self._on_section(save=False)

    def _on_section(self, save=True):
        i = self.nb.index(self.nb.select())
        self.hint.configure(text=self.HINTS[i])
        self.sync_bar()
        if save and self.app.settings.get("cleanup_section") != i:
            self.app.settings["cleanup_section"] = i
            save_settings(self.app.settings)

    def sync_bar(self):
        """The Quick clean / Deep scan switch on top shows unless the Quick clean results panel
        is open (that panel has the same tabs in its own header)."""
        cl = getattr(self, "cleaner", None)
        want = cl is not None and self.nb.select() == str(cl) and getattr(cl, "covered", True)
        if want and not self.bar.winfo_manager():
            self.bar.pack(fill="x", pady=(0, self.app.px(4)), before=self.nb)
        elif not want and self.bar.winfo_manager():
            self.bar.pack_forget()

    def show(self, section):
        """Open a section: the CleanerTab or JunkTab widget itself."""
        if section in (self.cleaner, self.junk):
            self.nb.select(section)

    def set_colors(self, c):
        self.seg.set_colors(c)


class DragScrollbar:
    """A scrollbar drawn on a list canvas that the mouse can use: drag the thumb, or click
    above / below it to jump there. It widens and darkens while the pointer is over it.
    The canvas provides self.offset, self.px, redraw() and _content_h()."""

    SB_ZONE = 18                                         # logical px at the right edge
    # (provided by the canvas this is mixed into; declared for the type checker only)
    px: "typing.Any"
    bind: "typing.Any"
    winfo_height: "typing.Any"
    winfo_width: "typing.Any"
    _content_h: "typing.Any"
    redraw: "typing.Any"
    if typing.TYPE_CHECKING:
        def __init__(self, *a: typing.Any, **k: typing.Any) -> None: ...

    def _sb_init(self):
        self._sb_drag = None                             # grab point inside the thumb while dragging
        self._sb_hover = False
        self.bind("<B1-Motion>", self._sb_motion, add="+")
        self.bind("<ButtonRelease-1>", self._sb_release, add="+")

    def _sb_metrics(self):
        H, total = self.winfo_height(), self._content_h()
        if total <= H or H < 20:
            return None
        th = max(self.px(36), H * H / total)
        ty = (H - th) * (self.offset / (total - H))
        return H, total, th, ty

    def _sb_hit(self, x):
        return self._sb_metrics() is not None and x >= self.winfo_width() - self.px(self.SB_ZONE)

    def _sb_set_hover(self, x):
        on = self._sb_hit(x)
        if on != self._sb_hover:
            self._sb_hover = on
            self.redraw()
        return on

    def _sb_press(self, e):
        """True when the click was on the scrollbar (the list should then ignore it)."""
        m = self._sb_metrics()
        if not m or not self._sb_hit(e.x):
            return False
        H, total, th, ty = m
        self._sb_drag = e.y - ty if ty <= e.y <= ty + th else th / 2   # outside the thumb: jump there
        self._sb_move(e.y)
        return True

    def _sb_move(self, y):
        m = self._sb_metrics()
        if not m:
            return
        H, total, th, _ty = m
        ty = min(max(0.0, y - self._sb_drag), H - th)
        self.offset = ty / (H - th) * (total - H) if H > th else 0
        self.redraw()

    def _sb_motion(self, e):
        if self._sb_drag is not None:
            self._sb_move(e.y)

    def _sb_release(self, _e):
        if self._sb_drag is not None:
            self._sb_drag = None
            self.redraw()

    def _sb_draw(self, c, W, H):
        m = self._sb_metrics()
        if not m:
            return
        px = self.px
        _H, _total, th, ty = m
        active = self._sb_hover or self._sb_drag is not None
        surf = c["surface"]
        if active:                                       # faint track while it can be grabbed
            round_rect(self, W - px(12), px(2), W - px(2), H - px(2), px(5),
                       fill=blend(surf, c["muted"], 0.10), outline="")
        x0 = W - (px(11) if active else px(7))
        round_rect(self, x0, ty + px(2), W - px(3), ty + th - px(2), px(4) if active else px(2),
                   fill=blend(surf, c["muted"], 0.75 if self._sb_drag is not None else 0.6 if active else 0.45),
                   outline="")


UNINST_BUCKETS = (("big", "More than 1 GB", 1 << 20), ("mid", "100 MB – 1 GB", 100 << 10),
                  ("small", "Less than 100 MB", 1), ("none", "Size unknown", 0))
_PUB_SUFFIX_RE = re.compile(r"[,.]?\s+(corporation|corp\.?|incorporated|inc\.?|llc|l\.l\.c\.|ltd\.?|limited|"
                            r"gmbh|co\.?,?\s*ltd\.?|s\.a\.|ag|b\.v\.)$", re.I)
_TILE_COLOURS = ("#3b82f6", "#8b5cf6", "#ec4899", "#f59e0b", "#10b981", "#06b6d4", "#ef4444", "#6366f1")


def publisher_key(pub):
    p = (pub or "").strip()
    for _ in range(2):
        p = _PUB_SUFFIX_RE.sub("", p).strip()
    return p


def fmt_day(d):
    try:
        return datetime.datetime.strptime(d, "%Y-%m-%d").strftime("%d %b %Y").lstrip("0")
    except (TypeError, ValueError):
        return ""


def fmt_kb(kb):
    return fmt_size(kb) or "—"


def draw_folder_big(cv, x, cy, s):
    """Blue folder like the group rows in the reference."""
    cv.create_polygon(x, cy - s * 0.34, x + s * 0.36, cy - s * 0.34, x + s * 0.46, cy - s * 0.24,
                      x + s, cy - s * 0.24, x + s, cy, x, cy, fill="#5aa2ff", outline="")
    round_rect(cv, x, cy - s * 0.2, x + s, cy + s * 0.36, max(2, s * 0.08), fill="#2f7cf6", outline="")
    cv.create_line(x + s * 0.06, cy - s * 0.14, x + s * 0.94, cy - s * 0.14, fill="#7db8ff", width=1)


class UninstallList(DragScrollbar, tk.Canvas):
    """Left column: size sections, publisher groups and app rows (only visible rows are drawn)."""

    SEC, GHEAD, APP = "sec", "ghead", "app"

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self.offset, self.hover = 0, None
        self.rows, self.boxes, self.total_h = [], {}, 0
        self.font = tkfont.Font(family=FONT, size=10, weight="bold")
        self._imgs = {}
        self._sb_init()
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    # ---- model -> rows ---------------------------------------------------------------
    def rebuild(self):
        px, tab = self.px, self.tab
        q = tab.search.get().strip().lower()
        progs = [e for e in tab.progs.values()
                 if not q or q in e["name"].lower() or q in e["publisher"].lower()]
        by_pub = {}
        for e in progs:
            k = publisher_key(e["publisher"])
            if k:
                by_pub.setdefault(k.lower(), (k, []))[1].append(e)
        units = []                                       # (kind, key, title, apps, size_kb)
        grouped = set()
        for key, (title, apps) in by_pub.items():
            if len(apps) >= 2:
                units.append(("group", key, title, apps, sum(a["size_kb"] for a in apps)))
                grouped.update(a["id"] for a in apps)
        for e in progs:
            if e["id"] not in grouped:
                units.append(("single", e["id"], e["name"], [e], e["size_kb"]))
        sk = tab.sort_key
        app_key = {"size": lambda a: (-a["size_kb"], a["name"].lower()),
                   "name": lambda a: a["name"].lower(),
                   "date": lambda a: (a["date"] == "", [-ord(ch) for ch in a["date"]], a["name"].lower())}[sk]
        unit_key = {"size": lambda u: (-u[4], u[2].lower()), "name": lambda u: u[2].lower(),
                    "date": lambda u: ([-ord(ch) for ch in max((a["date"] for a in u[3]), default="")], u[2].lower())}[sk]
        rows, y, boxes = [], px(6), {}
        for bkey, blabel, floor in UNINST_BUCKETS:
            if bkey == "none":
                members = [u for u in units if u[4] == 0]
            else:
                ceil = {"big": None, "mid": 1 << 20, "small": 100 << 10}[bkey]
                members = [u for u in units if u[4] >= floor and (ceil is None or u[4] < ceil)]
            if not members:
                continue
            members.sort(key=unit_key)
            rows.append({"t": self.SEC, "key": bkey, "label": blabel, "y": y, "h": px(38),
                         "count": sum(len(u[3]) for u in members)})
            y += px(38) + px(8)
            if bkey in tab.collapsed:
                continue
            run = None                                    # consecutive single apps share a box
            for kind, key, title, apps, size in members:
                if kind == "group":
                    if run is not None:
                        y += px(10)
                        run = None
                    bid = "g:" + key
                    start = y
                    rows.append({"t": self.GHEAD, "key": key, "title": title, "apps": apps, "size": size,
                                 "y": y, "h": px(62), "box": bid})
                    y += px(62)
                    if key not in tab.folded:
                        for a in sorted(apps, key=app_key):
                            rows.append({"t": self.APP, "e": a, "y": y, "h": px(54), "box": bid, "indent": True})
                            y += px(54)
                    boxes[bid] = (start, y)
                    y += px(10)
                else:
                    if run is None:
                        run = f"r:{bkey}:{len(rows)}"
                        boxes[run] = (y, y)
                    rows.append({"t": self.APP, "e": apps[0], "y": y, "h": px(54), "box": run, "indent": False})
                    y += px(54)
                    boxes[run] = (boxes[run][0], y)
            if run is not None:
                y += px(10)
            y += px(4)
        self.rows, self.boxes, self.total_h = rows, boxes, y + px(10)
        self.offset = max(0, min(self.offset, self.total_h - self.winfo_height()))
        self.redraw()

    # ---- input ---------------------------------------------------------------------------
    def _wheel(self, e):
        H = self.winfo_height()
        self.offset = max(0, min(max(0, self.total_h - H), self.offset - (e.delta / 120) * self.px(54) * 2))
        self.redraw()

    def _row_at(self, y):
        y += self.offset
        for i, r in enumerate(self.rows):
            if r["y"] <= y < r["y"] + r["h"]:
                return i
        return None

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            r = self.rows[i] if i is not None and i < len(self.rows) else None
            ok = r is not None and (r["t"] != self.APP or not r["e"]["no_remove"])
            self.configure(cursor="hand2" if ok else "")
            self.redraw()

    def _content_h(self):
        return self.total_h

    def _motion(self, e):
        if self._sb_drag is not None:
            return
        self._set_hover(None if self._sb_set_hover(e.x) else self._row_at(e.y))

    def _click(self, e):
        if self._sb_press(e):
            return
        i = self._row_at(e.y)
        if i is None:
            return
        r = self.rows[i]
        if r["t"] == self.SEC:
            self.tab.toggle_section(r["key"])
        elif r["t"] == self.GHEAD:
            self.tab.toggle_group(r["key"])
        else:
            self.tab.toggle_app(r["e"]["id"])

    def scroll_to(self, pid):
        for r in self.rows:
            if r["t"] == self.APP and r["e"]["id"] == pid:
                H = self.winfo_height()
                self.offset = max(0, min(max(0, self.total_h - H), r["y"] - H / 3))
                self.redraw()
                return True
        return False

    # ---- drawing -------------------------------------------------------------------------
    def _fit(self, text, width, font):
        if font.measure(text) <= width:
            return text
        lo, hi = 0, len(text)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if font.measure(text[:mid] + "…") <= width:
                lo = mid
            else:
                hi = mid - 1
        return text[:lo] + "…"

    def icon(self, e, x, cy, s, bg, c):
        rgba = self.tab.icons.get(e["id"])
        if rgba:
            key = (e["id"], bg)
            img = self._imgs.get(key)
            if img is None:
                img = rgba_to_photo(self, rgba, self.tab.icon_px, bg)
                self._imgs[key] = img
            self.create_image(x, cy, image=img, anchor="w")
            return
        col = _TILE_COLOURS[sum(map(ord, e["name"])) % len(_TILE_COLOURS)]
        round_rect(self, x, cy - s / 2, x + s, cy + s / 2, s * 0.24, fill=col, outline="")
        first = next((ch for ch in e["name"] if ch.isalnum()), "?")
        self.create_text(x + s / 2, cy, text=first.upper(), fill="#ffffff",
                         font=(HEAD, max(8, int(s / self.px(2.6))), "bold"))

    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        surf = c["surface"]
        self.configure(bg=surf)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 80:
            return
        if not self.rows:
            msg = ("Reading installed programs…" if tab.scanning else
                   "No programs match your search." if tab.progs else
                   "Press refresh to list installed programs." if not tab.scanned else "No programs found.")
            self.create_text(W / 2, px(70), text=msg, fill=c["muted"], font=(FONT, 10), width=W - px(40))
            return
        off = self.offset
        bx0, bx1 = px(6), W - px(12)
        line = blend(surf, c["border"], 0.55)
        box_fill = blend(surf, c["bg"], 0.35)
        # rounded boxes behind groups / runs of apps
        for bid, (y0, y1) in self.boxes.items():
            if y1 - off < 0 or y0 - off > H:
                continue
            round_rect(self, bx0, y0 - off, bx1, y1 - off, px(14), fill=box_fill, outline=line)
        sel = tab.selected
        prev_box = None
        for i, r in enumerate(self.rows):
            y0 = r["y"] - off
            if y0 > H or y0 + r["h"] < 0:
                prev_box = r.get("box")
                continue
            cy = y0 + r["h"] / 2
            hov = i == self.hover
            if r["t"] == self.SEC:
                round_rect(self, bx0, y0, bx1, y0 + r["h"], px(10), fill=box_fill if not hov else blend(box_fill, c["text"], 0.05),
                           outline=line)
                ch = px(5)
                cx = bx0 + px(18)
                if r["key"] in tab.collapsed:
                    self.create_line(cx - ch / 2, cy - ch, cx + ch / 2, cy, cx - ch / 2, cy + ch, fill=c["muted"],
                                     width=max(2, px(1.6)), capstyle="round", joinstyle="round")
                else:
                    self.create_line(cx - ch, cy - ch / 2, cx, cy + ch / 2, cx + ch, cy - ch / 2, fill=c["muted"],
                                     width=max(2, px(1.6)), capstyle="round", joinstyle="round")
                self.create_text(bx0 + px(34), cy, text=r["label"], anchor="w", fill=c["text"], font=(FONT, 9, "bold"))
                self.create_text(bx1 - px(16), cy, text=f"{r['count']} app{'s' if r['count'] != 1 else ''}",
                                 anchor="e", fill=c["muted"], font=(FONT, 9))
                prev_box = None
                continue
            if r.get("box") == prev_box:                  # separator between rows in one box
                self.create_line(bx0 + px(14), y0, bx1 - px(14), y0, fill=line)
            prev_box = r.get("box")
            if r["t"] == self.GHEAD:
                if hov:
                    round_rect(self, bx0 + px(3), y0 + px(3), bx1 - px(3), y0 + r["h"] - px(3), px(11),
                               fill=blend(box_fill, c["text"], 0.05), outline="")
                draw_folder_big(self, bx0 + px(14), cy + px(1), px(40))
                ch, cx = px(4.5), bx0 + px(70)
                if r["key"] in tab.folded:
                    self.create_line(cx - ch / 2, cy - ch, cx + ch / 2, cy, cx - ch / 2, cy + ch, fill=c["muted"],
                                     width=max(2, px(1.6)), capstyle="round", joinstyle="round")
                else:
                    self.create_line(cx - ch, cy - ch / 2, cx, cy + ch / 2, cx + ch, cy - ch / 2, fill=c["muted"],
                                     width=max(2, px(1.6)), capstyle="round", joinstyle="round")
                tx = bx0 + px(86)
                right_w = px(120)
                newest = max((a["date"] for a in r["apps"]), default="")
                self.create_text(tx, cy - px(9), text=self._fit(f"{r['title']} Group", bx1 - tx - right_w, self.font),
                                 anchor="w", fill=c["text"], font=self.font)
                self.create_text(tx, cy + px(10), text=fmt_day(newest), anchor="w", fill=c["muted"], font=(FONT, 9))
                self.create_text(bx1 - px(16), cy - px(9), text=fmt_kb(r["size"]), anchor="e", fill=c["text"],
                                 font=(FONT, 10, "bold"))
                self.create_text(bx1 - px(16), cy + px(10), text=f"{len(r['apps'])} Applications", anchor="e",
                                 fill=c["muted"], font=(FONT, 9))
                continue
            e = r["e"]
            on = e["id"] in sel
            row_bg = box_fill
            if on:
                row_bg = blend(box_fill, c["accent"], 0.18)
                round_rect(self, bx0 + px(3), y0 + px(3), bx1 - px(3), y0 + r["h"] - px(3), px(11),
                           fill=row_bg, outline=blend(box_fill, c["accent"], 0.55))
            elif hov and not e["no_remove"]:
                row_bg = blend(box_fill, c["text"], 0.05)
                round_rect(self, bx0 + px(3), y0 + px(3), bx1 - px(3), y0 + r["h"] - px(3), px(11),
                           fill=row_bg, outline="")
            ix = bx0 + (px(56) if r["indent"] else px(16))
            s = tab.icon_px
            self.icon(e, ix, cy, s, row_bg, c)
            if on:                                        # check badge on the icon
                bx, by, br = ix + s - px(2), cy - s / 2 + px(3), px(8)
                self.create_oval(bx - br, by - br, bx + br, by + br, fill=c["accent"], outline=row_bg, width=px(2))
                self.create_line(bx - br * 0.45, by, bx - br * 0.1, by + br * 0.35, bx + br * 0.5, by - br * 0.35,
                                 fill="#ffffff", width=max(2, px(1.6)), capstyle="round", joinstyle="round")
            tx = ix + s + px(12)
            right_w = px(118)
            name_col = c["muted"] if e["no_remove"] else c["text"]
            self.create_text(tx, cy - px(9), text=self._fit(e["name"], bx1 - tx - right_w, self.font), anchor="w",
                             fill=name_col, font=self.font)
            sub = fmt_day(e["date"]) or (e["publisher"] or "")
            if e["no_remove"]:
                sub = "Can't be removed here"
            self.create_text(tx, cy + px(10), text=sub, anchor="w", fill=c["muted"], font=(FONT, 9))
            self.create_text(bx1 - px(16), cy - px(9), text=fmt_kb(e["size_kb"]), anchor="e", fill=name_col,
                             font=(FONT, 10, "bold"))
            ver = e["version"]
            if ver:
                self.create_text(bx1 - px(16), cy + px(10), text=self._fit("v" + ver, right_w, self.font),
                                 anchor="e", fill=c["muted"], font=(FONT, 9))
        self._sb_draw(c, W, H)                            # draggable scrollbar


class UninstallPane(tk.Canvas):
    """Right side: the welcome illustration, or a review of the selected programs."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self.font = tkfont.Font(family=FONT, size=10, weight="bold")
        self._imgs = {}
        self._remove_ids = []                            # program id behind each "x" button
        # The picture (KIE art): redrawn on its own while the pointer is over it.
        self._art = AAImage(self)
        self._art_item = None
        self._ill = None                                 # (cx, cy, s) of the picture shown, or None
        self._hov = Spring(k=200, z=0.7)
        self._hover = False
        self._art_job = None
        self._t0 = self._last = time.perf_counter()
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._on_motion, add="+")
        self.bind("<Leave>", lambda _e: self._set_hover(False), add="+")
        # click handlers registered once; the canvas items they apply to are redrawn often
        self.tag_bind("zone", "<Button-1>", lambda _e: self._browse())
        self.tag_bind("clearsel", "<Button-1>", lambda _e: self.tab.clear_selection())
        self.tag_bind("removex", "<Button-1>", lambda _e: self._remove_clicked())
        for tag in ("zone", "clearsel", "removex"):
            self.tag_bind(tag, "<Enter>", lambda _e: self.configure(cursor="hand2"))
            self.tag_bind(tag, "<Leave>", lambda _e: self.configure(cursor=""))

    def _browse(self):
        if self.tab.enabled and self.tab.scanned:
            self.tab.browse_for_app()

    def _remove_clicked(self):
        for t in self.gettags("current"):
            if t.startswith("rm:"):
                i = int(t[3:])
                if i < len(self._remove_ids):
                    self.tab.toggle_app(self._remove_ids[i])
                return

    def _fit(self, text, width):
        return UninstallList._fit(self, text, width, self.font)

    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        self.delete("all")
        self._art_item, self._ill = None, None
        self.configure(bg=c["surface"])
        W, H = self.winfo_width(), self.winfo_height()
        if W < 120 or H < 120:
            return
        if self.tab.selected:
            self.review(c, W, H)
        else:
            self.welcome(c, W, H)

    # ---- nothing selected ----------------------------------------------------------------
    def welcome(self, c, W, H):
        px = self.px
        cx = W / 2
        self.create_text(cx, px(46), text="Uninstall applications", fill=c["text"], font=(HEAD, 18, "bold"))
        self.create_text(cx, px(92), text="Select applications on the left. Review them here.\n"
                                          "Each program's own uninstaller removes it.",
                         fill=c["muted"], font=(FONT, 10), justify="center")
        zone_h = px(96)
        zy1 = H - px(16)
        zy0 = zy1 - zone_h
        art_top, art_bot = px(128), zy0 - px(18)
        s = max(px(80), min(px(190), art_bot - art_top))
        self.illustration(cx, (art_top + art_bot) / 2, s, c)
        # dashed "browse" zone (a file picker: dropping files needs a library Tk doesn't have)
        zx0, zx1 = px(18), W - px(18)
        round_rect(self, zx0, zy0, zx1, zy1, px(14), fill=c["surface"], outline=blend(c["surface"], c["muted"], 0.55),
                   dash=(5, 4), width=max(1, px(1.2)), tags=("zone",))
        ic = zy0 + px(32)
        col = c["accent"]
        self.create_rectangle(cx - px(12), ic - px(2), cx + px(12), ic + px(10), outline=col, width=max(2, px(2)), tags=("zone",))
        self.create_line(cx, ic - px(16), cx, ic + px(4), fill=col, width=max(2, px(2.4)), tags=("zone",))
        self.create_line(cx - px(6), ic - px(3), cx, ic + px(4), cx + px(6), ic - px(3), fill=col, width=max(2, px(2.4)),
                         capstyle="round", joinstyle="round", tags=("zone",))
        t1 = self.create_text(0, 0, text="Browse", font=(FONT, 10, "bold"))
        t2 = self.create_text(0, 0, text=" for an app (.exe or shortcut) to find it in the list", font=(FONT, 10))
        w1 = self.bbox(t1)[2] - self.bbox(t1)[0]
        w2 = self.bbox(t2)[2] - self.bbox(t2)[0]
        self.delete(t1, t2)
        x = cx - (w1 + w2) / 2
        self.create_text(x, ic + px(30), text="Browse", anchor="w", fill=c["text"], font=(FONT, 10, "bold"), tags=("zone",))
        self.create_text(x + w1, ic + px(30), text=" for an app (.exe or shortcut) to find it in the list", anchor="w",
                         fill=c["muted"], font=(FONT, 10), tags=("zone",))

    # ---- the picture: flat KIE art on a blue tile; on hover the papers sink into the tray
    # and the bin's lid lifts ------------------------------------------------------------------
    TILE = ("#4a7cf5", "#1f45b8")
    DOTS = ((-0.86, -0.18, 0.045, 0.75), (-0.98, 0.18, 0.07, 0.45), (0.86, -0.28, 0.06, 0.8),
            (0.92, 0.14, 0.04, 0.55), (0.72, -0.44, 0.03, 0.5), (-0.74, 0.40, 0.035, 0.5))

    def illustration(self, cx, cy, s, c):
        if WelcomePage._art_ready():
            self._ill = (cx, cy, s)
            self._paint_art()
        else:
            self._illustration_drawn(cx, cy, s, c)

    @staticmethod
    def _art_box(cx, cy, s):
        """The picture's box: the tile plus the dots round it."""
        return cx - s * 1.2, cy - s * 0.66, cx + s * 1.2, cy + s * 0.66

    def _on_motion(self, e):
        over = False
        if self._ill and not self.tab.selected:
            cx, cy, s = self._ill
            over = abs(e.x - cx) <= s / 2 and abs(e.y - cy) <= s / 2
        self._set_hover(over)

    def _set_hover(self, on):
        if on != self._hover:
            self._hover = on
            self._hov.target = 1.0 if on else 0.0
            if self._art_job is None:
                self._last = time.perf_counter()
                self._art_job = self.after(1, self._tick)

    def _tick(self):
        self._art_job = None
        now = time.perf_counter()
        dt, self._last = min(0.05, max(0.0, now - self._last)), now
        if not self._ill or not self.winfo_viewable():
            self._hov.snap(self._hov.target)
            return
        if windows_animations_on():
            moving = self._hov.step(dt)
        else:
            self._hov.snap(self._hov.target)
            moving = False
        self._paint_art()
        if moving or (self._hover and windows_animations_on()):         # keeps swaying while hovered
            spent = int((time.perf_counter() - now) * 1000)
            self._art_job = self.after(max(1, 22 - spent), self._tick)

    def _paint_art(self):
        """The tile, its dots and the KIE parts, as one anti-aliased picture."""
        c = getattr(self.tab.app, "c", None)
        if not c or not self._ill:
            return
        cx, cy, s = self._ill
        h = max(0.0, min(1.0, self._hov.x))
        anim = windows_animations_on()
        t = (time.perf_counter() - self._t0) if anim else 0.0
        surf = c["surface"]
        p = AAPainter()
        # floating dots: they drift out a little and twinkle on hover
        for k, (dx, dy, r, a) in enumerate(self.DOTS):
            rr = s * r * (1 + 0.25 * h * math.sin(t * 4 + k))
            ox, oy = cx + dx * s * (1 + 0.06 * h), cy + dy * s - s * 0.04 * h * math.sin(t * 2 + k * 1.3)
            p.oval(ox - rr, oy - rr, ox + rr, oy + rr, fill=blend(surf, "#5aa2ff", a))
        # the tile lifts a little
        lift = s * 0.03 * self._hov.x
        x0, y0, x1, y1 = cx - s / 2, cy - s / 2 - lift, cx + s / 2, cy + s / 2 - lift
        p.vgrad(x0, y0, x1, y1, s * 0.24, self.TILE[0], self.TILE[1])
        # the art: the tray (back, papers, front) and the bin glyph on the tray's front
        A = s * 0.8
        ax, ay = cx - A / 2, y0 + s * 0.1
        sink = A * 0.17 * h                                   # the papers drop into the tray
        sway = 4.0 * h * math.sin(t * 5)
        p.sprite(("tray", "back"), ax, ay, A)
        p.sprite(("tray", "papers"), ax, ay + sink, A, angle=sway)
        p.sprite(("tray", "front"), ax, ay, A)
        G = A * 0.2
        gx, gy = cx - G / 2, ay + A * 0.9 - G / 2
        p.sprite(("bin", "bin"), gx, gy, G)
        p.sprite(("bin", "lid"), gx, gy - G * 0.06 * h, G, pivot=UNINSTALL_ART["bin"]["lid"]["pivot"],
                 angle=35 * h)
        if self._art_item is not None:
            self.delete(self._art_item)
        self._art_item = self._art.show(p, *self._art_box(cx, cy, s), surf)

    def _illustration_drawn(self, cx, cy, s, c):
        """App-style tile: a tray of stacked file cards with a bin on the front, floating dots
        (drawn; used if the KIE pictures can't be loaded)."""
        px = self.px
        x0, y0, x1, y1 = cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2
        surf = c["surface"]
        # floating dots
        for dx, dy, r, a in ((-0.86, -0.18, 0.045, 0.75), (-0.98, 0.18, 0.07, 0.45), (0.86, -0.28, 0.06, 0.8),
                             (0.92, 0.14, 0.04, 0.55), (0.72, -0.44, 0.03, 0.5), (-0.74, 0.40, 0.035, 0.5)):
            rr = s * r
            col = blend(surf, "#5aa2ff", a)
            self.create_oval(cx + dx * s - rr, cy + dy * s - rr, cx + dx * s + rr, cy + dy * s + rr, fill=col, outline="")
        # glow + tile with a vertical gradient
        g0, g1 = "#5b9dff", "#1f5fe0"
        n = max(8, int(s / 3))
        for i in range(n):
            self.create_rectangle(x0, y0 + i * s / n, x1, y0 + (i + 1) * s / n + 1,
                                  fill=blend(g0, g1, i / (n - 1)), outline="")
        _corner_masks(self, x0, y0, x1, y1, s * 0.24, surf)
        # stacked cards in the tray
        for k, (wf, top) in enumerate(((0.44, 0.17), (0.50, 0.24), (0.56, 0.31), (0.62, 0.38))):
            col = blend("#ffffff", g0, 0.12 + k * 0.06)
            round_rect(self, cx - s * wf / 2, y0 + s * top, cx + s * wf / 2, y0 + s * (top + 0.16), s * 0.03,
                       fill=col, outline="")
        # tray front
        tx0, tx1, ty0, ty1 = x0 + s * 0.14, x1 - s * 0.14, y0 + s * 0.44, y1 - s * 0.12
        notch = s * 0.13
        self.create_polygon(tx0, ty0, cx - notch, ty0, cx - notch * 0.7, ty0 + s * 0.07, cx + notch * 0.7, ty0 + s * 0.07,
                            cx + notch, ty0, tx1, ty0, tx1, ty1 - s * 0.05, tx1 - s * 0.05, ty1, tx0 + s * 0.05, ty1,
                            tx0, ty1 - s * 0.05, fill="#3f86ff", outline="")
        self.create_line(tx0, ty0, cx - notch, ty0, cx - notch * 0.7, ty0 + s * 0.07, cx + notch * 0.7, ty0 + s * 0.07,
                         cx + notch, ty0, tx1, ty0, fill="#8cc0ff", width=max(1, px(1.2)))
        # bin symbol on the tray
        bw, by = s * 0.16, ty0 + (ty1 - ty0) * 0.58
        w = max(2, px(2.2))
        self.create_line(cx - bw * 0.62, by - bw * 0.62, cx + bw * 0.62, by - bw * 0.62, fill="#ffffff", width=w, capstyle="round")
        self.create_line(cx - bw * 0.22, by - bw * 0.86, cx + bw * 0.22, by - bw * 0.86, fill="#ffffff", width=w, capstyle="round")
        self.create_polygon(cx - bw * 0.48, by - bw * 0.42, cx + bw * 0.48, by - bw * 0.42, cx + bw * 0.38, by + bw * 0.62,
                            cx - bw * 0.38, by + bw * 0.62, fill="#ffffff", outline="")
        for k in (-0.17, 0.17):
            self.create_line(cx + bw * k, by - bw * 0.22, cx + bw * k, by + bw * 0.42, fill="#3f86ff", width=max(1, px(1.4)))

    # ---- review of the selection -------------------------------------------------------
    def review(self, c, W, H):
        px, tab = self.px, self.tab
        chosen = tab.chosen()
        n = len(chosen)
        total = sum(e["size_kb"] for e in chosen)
        self.create_text(px(26), px(40), text="Ready to uninstall", anchor="w", fill=c["text"], font=(HEAD, 18, "bold"))
        self.create_text(px(26), px(74), anchor="w", fill=c["muted"], font=(FONT, 10),
                         text=f"{n} application{'s' if n != 1 else ''} selected"
                              + (f" · about {fmt_size(total)}" if total else ""))
        self.create_text(W - px(26), px(74), text="Clear selection", anchor="e", fill=c["accent"],
                         font=(FONT, 10, "bold"), tags=("clearsel",))
        self._remove_ids = []
        self.create_line(px(26), px(98), W - px(26), px(98), fill=blend(c["surface"], c["border"], 0.8))
        risky = [e for e in chosen if e["risky"]]
        bottom = H - (px(70) if risky else px(16))
        rh = px(58)
        y = px(108)
        shown = 0
        for e in chosen:
            if y + rh > bottom:
                break
            cy = y + rh / 2
            s = tab.icon_px
            UninstallList.icon(self, e, px(26), cy, s, c["surface"], c)
            tx = px(26) + s + px(14)
            self.create_text(tx, cy - px(9), text=self._fit(e["name"], W - tx - px(150)), anchor="w",
                             fill=c["text"], font=self.font)
            sub = " · ".join(x for x in (e["publisher"], ("v" + e["version"]) if e["version"] else "") if x)
            self.create_text(tx, cy + px(10), text=self._fit(sub or "Unknown publisher", W - tx - px(150)), anchor="w",
                             fill=c["warn"] if e["risky"] else c["muted"], font=(FONT, 9))
            self.create_text(W - px(66), cy, text=fmt_kb(e["size_kb"]), anchor="e", fill=c["text"], font=(FONT, 10, "bold"))
            xx, r = W - px(40), px(11)
            tags = ("removex", f"rm:{len(self._remove_ids)}")
            self._remove_ids.append(e["id"])
            self.create_oval(xx - r, cy - r, xx + r, cy + r, fill=blend(c["surface"], c["text"], 0.07), outline="", tags=tags)
            k = px(4)
            self.create_line(xx - k, cy - k, xx + k, cy + k, fill=c["muted"], width=max(2, px(1.6)), tags=tags)
            self.create_line(xx - k, cy + k, xx + k, cy - k, fill=c["muted"], width=max(2, px(1.6)), tags=tags)
            y += rh
            shown += 1
        if shown < n:
            self.create_text(px(26), y + px(12), text=f"+ {n - shown} more", anchor="w", fill=c["muted"], font=(FONT, 9, "bold"))
        if risky:
            ry0 = H - px(62)
            round_rect(self, px(20), ry0, W - px(20), H - px(10), px(10), fill=blend(c["surface"], c["warn"], 0.12), outline="")
            self.create_text(px(34), (ry0 + H - px(10)) / 2, anchor="w", width=W - px(70), fill=c["warn"], font=(FONT, 9),
                             text=f"{len(risky)} of these look system-related (runtimes, drivers or frameworks). "
                                  "Other programs or hardware may depend on them.")


class UninstallTab(ttk.Frame):
    """Installed programs grouped by size and publisher (left), with a review pane (right).
    Each program's own uninstaller does the removal, one after another."""

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(10), 0, 0))
        self.app, self.enabled = app, True
        self.scanned = self.scanning = False
        self.progs, self.selected = {}, set()
        self.icons = {}                                  # program id -> RGBA bytes
        self.icon_px = px(30)
        self.sort_key = "size"
        self.collapsed, self.folded = set(), set()      # closed size sections / publisher groups
        self._auto_done = False
        self._icon_job = None
        self._steps, self._abort = {}, False             # the scan screen's steps; Abort Scan pressed?

        # The results panel (as in the mockup). The older list and review pane below are
        # still built (the tab's code keeps them current) but not shown.
        self.view, self.sel_key = 0, None                  # tab: 0 all, 1 large, 2 recently installed
        self.panel = ResultsPanel(self, app, self, "Installed programs", self._tabs(), placeholder="Search apps")
        self.panel.pack(fill="both", expand=True)
        card = tk.Frame(self, highlightthickness=1, bd=0)
        card.rowconfigure(0, weight=1)
        card.columnconfigure(0, weight=6, uniform="un")
        card.columnconfigure(2, weight=7, uniform="un")
        left = ttk.Frame(card, style="Card.TFrame", padding=(px(14), px(14), px(4), px(6)))
        left.grid(row=0, column=0, sticky="nsew")
        head = ttk.Frame(left, style="Card.TFrame")
        head.pack(fill="x", pady=(0, px(10)), padx=(0, px(10)))
        self.mag = tk.Canvas(head, width=px(22), height=px(22), highlightthickness=0, bd=0)
        self.mag.pack(side="left", padx=(px(2), px(6)))
        self.search = tk.StringVar()
        self.search.trace_add("write", lambda *_a: self.list.rebuild())
        self.entry = ttk.Entry(head, textvariable=self.search)
        self.entry.pack(side="left", fill="x", expand=True)
        self.hint = tk.Label(self.entry, text="Search apps", bd=0, padx=0, pady=0, cursor="xterm",
                             font=(FONT, 10))
        self.hint.bind("<Button-1>", lambda _e: self.entry.focus_set())
        self.search.trace_add("write", lambda *_a: self._update_hint())
        self.refresh_btn = tk.Canvas(head, width=px(30), height=px(30), highlightthickness=0, bd=0, cursor="hand2")
        self.refresh_btn.pack(side="right", padx=(px(6), 0))
        self.refresh_btn.bind("<Button-1>", lambda _e: self.start_scan())
        self.sort_lbl = tk.Canvas(head, width=px(76), height=px(30), highlightthickness=0, bd=0, cursor="hand2")
        self.sort_lbl.pack(side="right", padx=(px(8), 0))
        self.sort_lbl.bind("<Button-1>", self._sort_menu)
        self.list = UninstallList(left, self)
        self.list.pack(fill="both", expand=True)
        self.divider = tk.Frame(card, width=1, bd=0, highlightthickness=0)
        self.divider.grid(row=0, column=1, sticky="ns", pady=px(18))
        right = ttk.Frame(card, style="Card.TFrame", padding=(px(6), px(12), px(14), px(14)))
        right.grid(row=0, column=2, sticky="nsew")
        self.pane = UninstallPane(right, self)
        self.pane.pack(fill="both", expand=True)
        foot = ttk.Frame(right, style="Card.TFrame")
        foot.pack(fill="x", pady=(px(10), 0))
        self.btn_go = GradientButton(foot, text="Uninstall", style="Accent.TButton", command=self.start_uninstall,
                                     state="disabled", width=14)
        self.btn_go.pack(side="right")
        self.menu = tk.Menu(self, tearoff=0)
        for key, label in (("size", "Size"), ("name", "Name"), ("date", "Date installed")):
            self.menu.add_command(label=label, command=lambda k=key: self.set_sort(k))
        self.bind("<Map>", lambda _e: self._first_show(), add="+")
        # The scan screen covers the results until the first scan (see ScanOrb).
        self.orb = UninstallScanOrb(self)
        self.orb.place(x=0, y=0, relwidth=1, relheight=1)
        self.orb.kick()

    # ---- small controls ----------------------------------------------------------------
    def _draw_controls(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.app.px
        for cv in (self.mag, self.refresh_btn, self.sort_lbl):
            cv.delete("all")
            cv.configure(bg=c["surface"])
        m = self.mag
        m.create_oval(px(3), px(3), px(14), px(14), outline=c["muted"], width=max(2, px(1.8)))
        m.create_line(px(13), px(13), px(19), px(19), fill=c["muted"], width=max(2, px(2)), capstyle="round")
        s = self.sort_lbl
        label = {"size": "Size", "name": "Name", "date": "Date"}[self.sort_key]
        s.create_text(px(60), px(15), text=label, anchor="e", fill=c["text"], font=(FONT, 9, "bold"))
        s.create_line(px(64), px(12), px(68), px(17), px(72), px(12), fill=c["muted"], width=max(2, px(1.6)),
                      capstyle="round", joinstyle="round")
        try:
            self.hint.configure(bg=self.app.style.lookup("TEntry", "fieldbackground") or c["surface2"],
                                fg=c["muted"])
        except tk.TclError:
            self.hint.configure(bg=c["surface2"], fg=c["muted"])
        self._update_hint()
        r = self.refresh_btn
        r.create_oval(px(2), px(2), px(28), px(28), fill=blend(c["surface"], c["text"], 0.06), outline="")
        r.create_arc(px(8), px(8), px(22), px(22), start=60, extent=280, style="arc", outline=c["muted"], width=max(2, px(1.8)))
        r.create_polygon(px(19), px(5), px(23), px(11), px(16), px(11), fill=c["muted"], outline="")

    def _update_hint(self):
        if self.search.get():
            self.hint.place_forget()
        else:
            self.hint.place(x=self.app.px(8), rely=0.5, anchor="w")

    def _sort_menu(self, e):
        c = self.app.c
        self.menu.configure(bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                            activeforeground=c["accent_text"], bd=0, font=(FONT, 10))
        self.menu.tk_popup(e.x_root, e.y_root + self.app.px(14))

    def set_sort(self, key):
        self.sort_key = key
        self._draw_controls()
        self.list.rebuild()

    # ---- state ---------------------------------------------------------------------------
    def chosen(self):
        return [self.progs[i] for i in self.progs if i in self.selected]

    def toggle_section(self, key):
        self.collapsed ^= {key}
        self.list.rebuild()

    def toggle_group(self, key):
        self.folded ^= {key}
        self.list.rebuild()

    def toggle_app(self, pid):
        e = self.progs.get(pid)
        if not self.enabled or not e or e["no_remove"]:
            return
        self.selected ^= {pid}
        self.refresh()

    def clear_selection(self):
        self.selected.clear()
        self.refresh()

    def refresh(self):
        self.list.redraw()
        self.pane.redraw()
        self._refresh_btn()

    def _refresh_btn(self):
        n = len(self.selected)
        self.btn_go.configure(text=f"Uninstall ({n})" if n else "Uninstall",
                              state="normal" if (n and self.enabled) else "disabled")
        if self.sel_key and self.sel_key not in self.progs:
            self.sel_key = None
        self.panel.set_tabs(self._tabs(), self.view)
        self.panel.refresh()

    # ---- the results panel's questions (see ResultsPanel) ---------------------------------------
    RECENT_DAYS = 60

    def _recent(self, e):
        try:
            d = datetime.datetime.strptime(e.get("date") or "", "%Y-%m-%d")
        except ValueError:
            return False
        return (datetime.datetime.now() - d).days <= self.RECENT_DAYS

    def _shown_progs(self):
        ps = list(self.progs.values())
        if self.view == 1:
            ps = [e for e in ps if e["size_kb"] >= (1 << 20)]
        elif self.view == 2:
            ps = [e for e in ps if self._recent(e)]
        return ps

    def _tabs(self):
        ps = list(self.progs.values())
        done = self.scanned
        return [("All apps", "apps", len(ps) if done else None),
                ("Large", "disk", sum(1 for e in ps if e["size_kb"] >= (1 << 20)) if done else None),
                ("Recently installed", "clock", sum(1 for e in ps if self._recent(e)) if done else None)]

    def _row(self, e):
        bits = [b for b in (e.get("publisher"), e.get("date")) if b]
        return {"key": e["id"], "title": e["name"], "sub": " \u00b7 ".join(bits),
                "right": fmt_kb(e["size_kb"]) if e["size_kb"] else "",
                "tick": None if e["no_remove"] else ("on" if e["id"] in self.selected else "off"),
                "dim": e["no_remove"]}

    def rp_groups(self):
        ps = self._shown_progs()
        out = []
        if self.view == 2:                                   # newest first, one group
            ps.sort(key=lambda e: (e.get("date") or ""), reverse=True)
            if ps:
                out.append({"key": "recent", "name": f"Installed in the last {self.RECENT_DAYS} days", "icon": "clock",
                            "count": f"{len(ps)} app{'s' if len(ps) != 1 else ''}", "rows": [self._row(e) for e in ps],
                            "tick": self._gtick(ps)})
            return out
        for bkey, blabel, floor in UNINST_BUCKETS:
            if bkey == "none":
                mem = [e for e in ps if e["size_kb"] == 0]
            else:
                ceil = {"big": None, "mid": 1 << 20, "small": 100 << 10}[bkey]
                mem = [e for e in ps if e["size_kb"] >= floor and (ceil is None or e["size_kb"] < ceil)]
            if not mem:
                continue
            key = {"size": lambda e: (-e["size_kb"], e["name"].lower()), "name": lambda e: e["name"].lower(),
                   "date": lambda e: (e.get("date") or "")}[self.sort_key]
            mem.sort(key=key, reverse=self.sort_key == "date")
            out.append({"key": bkey, "name": blabel, "icon": "disk",
                        "count": f"{len(mem)} app{'s' if len(mem) != 1 else ''}", "rows": [self._row(e) for e in mem],
                        "tick": self._gtick(mem)})
        return out

    def _gtick(self, ps):
        ok = [e for e in ps if not e["no_remove"]]
        if not ok:
            return None
        k = sum(1 for e in ok if e["id"] in self.selected)
        return "on" if k == len(ok) else "part" if k else "off"

    def rp_all(self):
        if not self.scanned:
            return None, "Reading installed programs\u2026" if self.scanning else "Not scanned yet"
        n = len(self.selected)
        return None, (f"{n} selected \u00b7 {fmt_kb(sum(self.progs[i]['size_kb'] for i in self.selected))}" if n
                      else "Tick the programs to remove")

    def rp_selected(self):
        return self.sel_key

    def rp_tick(self, key):
        self.toggle_app(key)

    def rp_tick_group(self, gkey):
        if not self.enabled:
            return
        g = next((g for g in self.rp_groups() if g["key"] == gkey), None)
        if not g:
            return
        ids = [r["key"] for r in g["rows"] if r["tick"] is not None]
        if all(i in self.selected for i in ids):
            self.selected -= set(ids)
        else:
            self.selected |= set(ids)
        self.refresh()

    def rp_tick_all(self):
        pass

    def rp_switch(self, key):
        pass

    def rp_select(self, key):
        self.sel_key = None if key == self.sel_key else key
        self.panel.refresh()

    def rp_rescan(self):
        self.start_scan()

    def rp_busy(self):
        return self.scanning or not self.enabled or self.app.busy

    def rp_empty(self):
        return ("Reading installed programs\u2026" if self.scanning else
                {0: "No programs found.", 1: "No programs larger than 1 GB.",
                 2: f"Nothing installed in the last {self.RECENT_DAYS} days."}[self.view] if self.scanned
                else "Press refresh to list your programs.")

    def rp_detail(self):
        e = self.progs.get(self.sel_key or "")
        if e is None:
            return None
        kv = [("Publisher", e.get("publisher") or "-"), ("Version", e.get("version") or "-"),
              ("Installed", e.get("date") or "-"), ("Size", fmt_kb(e["size_kb"]) if e["size_kb"] else "Unknown")]
        if e.get("location"):
            kv.append(("Location", e["location"]))
        btns = []
        if not e["no_remove"] and self.enabled:
            on = e["id"] in self.selected
            btns.append(("Remove from the list" if on else "Add to the list", "trash" if not on else "x",
                         lambda: self.toggle_app(e["id"])))
        if e.get("location") and os.path.isdir(e["location"]):
            btns.append(("Open its folder", "folder", lambda: os.startfile(e["location"])))
        text = ("Windows marks this program as not removable." if e["no_remove"] else
                "Careful: this looks like part of Windows or a driver. Removing it can stop things working."
                if e.get("risky") else "")
        return {"icon": "apps", "title": e["name"], "sub": e.get("publisher") or "",
                "right": fmt_kb(e["size_kb"]) if e["size_kb"] else "", "text": text, "kv": kv, "buttons": btns}

    def rp_intro(self):
        n = len(self.selected)
        if n:
            return ("trash", f"{n} program{'s' if n != 1 else ''} ready to uninstall",
                    "Each program's own uninstaller removes it, one after another.",
                    "Afterwards, leftover files and settings can be cleaned up too.")
        return ("trash", "Uninstall applications", "Select applications on the left and review them here.",
                "Each program's own uninstaller removes it. Afterwards, leftover files and settings can be cleaned up too.")

    def rp_intro_buttons(self):
        return [("Browse for an app", "folder", self.browse_for_app)]

    def rp_footer(self):
        n = len(self.selected)
        size = sum(self.progs[i]["size_kb"] for i in self.selected if i in self.progs)
        ready = self.enabled and not self.scanning
        return ("Each program's own uninstaller removes it.",
                f"{n} selected \u00b7 {fmt_kb(size)}" if n and size else f"{n} selected" if self.scanned else "",
                ("Refresh", ready),
                (f"Uninstall {n} program{'s' if n != 1 else ''}" if n else "Uninstall", bool(ready and n)))

    def rp_secondary(self):
        self.start_scan()

    def rp_primary(self):
        self.start_uninstall()

    def rp_tab(self, i):
        self.view, self.sel_key = i, None
        self.panel.list.top = 0.0
        self.panel.refresh()

    def set_enabled(self, enabled):
        self.enabled = enabled
        self.entry.configure(state="normal" if enabled else "disabled")
        self.refresh()
        if self.orb.mode == "idle":
            self.orb._draw()                             # Scan dims while another task runs

    def configure_tags(self, c):
        """Theme change (name kept from the table version this tab used to have)."""
        self.panel.apply_colors(c)
        self.orb._draw()
        self.divider.configure(bg=blend(c["surface"], c["border"], 0.9))
        self.list._imgs.clear()
        self.pane._imgs.clear()
        self._draw_controls()
        self.list.redraw()
        self.pane.redraw()

    def _first_show(self):
        """(The scan screen waits for Scan now, as on the other pages.)"""

    # ---- find a program from its .exe / shortcut ---------------------------------------
    def browse_for_app(self):
        path = filedialog.askopenfilename(parent=self.app, title="Choose an app or its shortcut",
                                          filetypes=[("Apps and shortcuts", "*.exe *.lnk"), ("All files", "*.*")])
        if not path:
            return
        target = path
        if path.lower().endswith(".lnk"):
            try:
                target = _shortcut_target(path)[0] or path      # (target, arguments)
            except Exception:
                target = path
        real = os.path.normcase(os.path.realpath(target))
        best, best_len = None, 0
        for e in self.progs.values():
            loc = e.get("location", "")
            if loc:
                lr = os.path.normcase(os.path.realpath(loc)).rstrip("\\/")
                if (real == lr or real.startswith(lr + os.sep)) and len(lr) > best_len:
                    best, best_len = e, len(lr)
        if best is None:                                   # fall back to the file name
            stem = os.path.splitext(os.path.basename(target))[0].lower()
            for e in self.progs.values():
                if len(stem) >= 4 and stem in e["name"].lower().replace(" ", ""):
                    best = e
                    break
        if best is None:
            messagebox.showinfo("Uninstaller", "That file doesn't match a program in the list. "
                                               "Try the search box instead.", parent=self.app)
            return
        if best["no_remove"]:
            messagebox.showinfo("Uninstaller", f"{best['name']} is marked by Windows as not removable.", parent=self.app)
            return
        self.search.set("")
        self.selected.add(best["id"])
        self.collapsed.clear()
        for k in list(self.folded):
            self.folded.discard(k)
        self.list.rebuild()
        self.list.scroll_to(best["id"])
        self.refresh()

    # ---- scan ------------------------------------------------------------------------------
    def start_scan(self, show=False):
        """show: with the scan screen (its Scan button); otherwise a quiet refresh of the list."""
        if self.app.busy or self.scanning:
            return
        self._auto_done = True
        self.scanning, self._abort = True, False
        if show:
            self._steps = {}
            self.orb.begin_scan()
        self.app.set_nav_badge(self, "…", "muted")
        self.app._set_busy(True, "Reading the list of installed programs...")
        self.list.rebuild()
        self._refresh_btn()
        self.app.run_task(self._scan_worker)

    def _scan_worker(self):
        self.app.log("Scanning installed programs...")
        try:
            progs, err = read_installed_programs(), None
        except Exception as exc:
            progs, err = [], str(exc)
        if err:
            self.app.log(f"ERROR: could not read installed programs: {err}")
        self.app.ui(lambda: self._scan_done(progs, err))

    def abort_scan(self):
        """Abort Scan: back to the start button at once; the list read, when it comes, is
        dropped (reading the registry can't be stopped half-way)."""
        self._abort = True
        self.orb.abort()

    def _scan_done(self, progs, err):
        if self._abort:
            self.scanning, self._abort = False, False
            self.app.set_nav_badge(self, str(len(self.progs)) if self.progs else None, "muted")
            self.app._set_busy(False, "Program scan aborted.", ok=None)
            self._refresh_btn()
            self.orb._draw()
            return
        if err:
            self._steps = {"read": ("error", "bad"), "remove": ("error", "bad")}
        else:
            k = sum(1 for e in progs if not e["no_remove"])
            self._steps = {"read": (f"{len(progs)} found", None), "remove": (f"{k} can be removed", "good")}
        if self.orb.mode == "scan":                      # the count pops up, then the list shows
            self.orb.finish(len(progs), bool(err))
        self.scanning = False
        self.scanned = True
        self.progs = {e["id"]: e for e in progs}
        self.selected &= set(self.progs)
        self.list.rebuild()
        self.refresh()
        self.app.set_nav_badge(self, "!" if err else str(len(progs)) if progs else None,
                               "bad" if err else "muted")
        msg = "Program scan failed - see log." if err else f"Found {len(progs)} installed programs."
        if not err:
            self.app.log(msg)
        self.app._set_busy(False, msg, ok=not err)
        todo = [(e["id"], e.get("icon", "")) for e in progs if e["id"] not in self.icons and e.get("icon")]
        if todo:
            threading.Thread(target=self._icon_worker, args=(todo,), daemon=True).start()

    def _icon_worker(self, todo):
        """Real program icons, read in the background; the list fills them in as they arrive."""
        for pid, ref in todo:
            try:
                p = parse_icon_ref(ref)
                rgba = extract_icon_rgba(p[0], p[1], self.icon_px) if p else None
            except Exception:
                rgba = None
            if rgba:
                self.app.ui(lambda pid=pid, rgba=rgba: self._got_icon(pid, rgba))

    def _got_icon(self, pid, rgba):
        self.icons[pid] = rgba
        if self._icon_job is None:                        # repaint at most ~6 times a second
            self._icon_job = self.after(160, self._icons_paint)

    def _icons_paint(self):
        self._icon_job = None
        self.list.redraw()
        if self.selected:
            self.pane.redraw()

    # ---- uninstall (unchanged flow) ------------------------------------------------------
    def start_uninstall(self):
        app = self.app
        chosen = self.chosen()
        if app.busy or not chosen:
            return
        names = "\n".join("  - " + e["name"] for e in chosen[:15])
        if len(chosen) > 15:
            names += f"\n  ...and {len(chosen) - 15} more"
        risky = [e["name"] for e in chosen if e["risky"]]
        warn = ("\n\nCareful: these look system-related, and other programs or hardware may "
                "depend on them:\n" + "\n".join("  - " + n for n in risky[:8])) if risky else ""
        if not messagebox.askyesno(
                "Confirm uninstall",
                f"Uninstall {len(chosen)} program(s)?\n\n{names}{warn}\n\n"
                "Each program's own uninstaller will run, one after another. Some will show their "
                "own window and ask you to confirm. This cannot be undone.",
                icon="warning", default="no", parent=app):
            return
        app._set_busy(True, "Uninstalling... follow any uninstaller windows that appear.")
        app.run_task(self._uninstall_worker, (chosen,), critical=True)

    def _uninstall_worker(self, items):
        app = self.app
        ok = skipped = failed = 0
        total = len(items)
        restart = False
        self._removed = []
        for i, e in enumerate(items):
            app.progress_to(i / total, (i + 0.9) / total, 0.4)
            app.log(f"Uninstalling {e['name']}...")
            try:
                status, detail = run_uninstall(e, app.log)
            except Exception as exc:
                status, detail = "failed", str(exc)
            if status == "removed":
                ok += 1
                self._removed.append(e)
                restart = restart or "restart" in detail
                app.log(f"[OK]     {e['name']} was removed" + (f" ({detail})" if detail else ""))
                add_history(f"Uninstalled {e['name']}", " ".join(x for x in (e.get("version", ""), e.get("publisher", ""))
                                                                  if x), "uninstall")
            elif status == "cancelled":
                skipped += 1
                app.log(f"Skipped: {e['name']} - {detail}")
            else:
                failed += 1
                app.log(f"[FAILED] {e['name']}: {detail}")
        app.log(f"Done: {ok} removed, {skipped} cancelled, {failed} failed.")
        app.ui(lambda: self._uninstall_done(ok, skipped, failed, restart))

    def _uninstall_done(self, ok, skipped, failed, restart):
        app = self.app
        app._set_busy(False, f"Finished: {ok} removed, {skipped} cancelled, {failed} failed.", ok=(failed == 0))
        extra = "\n\nA restart is needed to finish some removals." if restart else ""
        messagebox.showinfo("Uninstall finished",
                            f"{ok} removed, {skipped} cancelled, {failed} failed.{extra}", parent=app)
        self.selected.clear()
        removed = list(getattr(self, "_removed", []))
        if removed:                                   # look for what the uninstallers left behind
            app.status.set("Looking for leftovers of the removed programs...")

            def work():
                try:
                    found = find_leftovers(removed, read_installed_programs())
                except Exception as exc:
                    app.log(f"Leftover scan failed: {exc}")
                    found = []
                app.ui(lambda: self._leftovers_found(found))
            threading.Thread(target=work, daemon=True).start()
        else:
            self.start_scan()

    def _leftovers_found(self, found):
        app = self.app
        app.log(f"Leftovers found: {len(found)}." if found else "No leftovers found.")
        if found:
            LeftoversDialog(app, found, on_close=self.start_scan)
        else:
            app.status.set("No leftovers found.")
            self.start_scan()


class LeftoversDialog(tk.Toplevel):
    """What uninstallers left behind, ticked for removal: folders go to the Recycle Bin and
    registry keys are backed up to a .reg file first, so all of it can be brought back."""

    def __init__(self, app, items, on_close=None):
        super().__init__(app)
        self.app, self.items, self.on_close = app, items, on_close
        self.ticked = set(range(len(items)))
        c, px = app.c, app.px
        self.title("Leftovers found")
        self.configure(bg=c["surface"])
        self.transient(app)
        self.protocol("WM_DELETE_WINDOW", self._done)
        body = ttk.Frame(self, style="Card.TFrame", padding=(px(22), px(18)))
        body.pack(fill="both", expand=True)
        total = sum(it["size"] for it in items)
        ttk.Label(body, text=f"{len(items)} leftover{'s' if len(items) != 1 else ''} found"
                  + (f" · {fmt_bytes(total)}" if total else ""),
                  style="CardText.TLabel", font=(HEAD, 13, "bold")).pack(anchor="w")
        ttk.Label(body, text="The uninstallers left these behind. Untick anything you want to keep. Folders go "
                             "to the Recycle Bin and settings are backed up first, so you can bring them back.",
                  style="CardMuted.TLabel", wraplength=px(640), justify="left").pack(anchor="w", pady=(px(4), px(12)))
        self.tree = ttk.Treeview(body, columns=("sel", "what", "why", "size"), show="headings", height=min(10, len(items)),
                                 selectmode="none")
        for col, text, w, anchor in (("sel", "", 36, "center"), ("what", "Leftover", 380, "w"),
                                     ("why", "Why it's listed", 230, "w"), ("size", "Size", 80, "e")):
            self.tree.heading(col, text=text, anchor=typing.cast(typing.Any, anchor))
            self.tree.column(col, width=px(w), anchor=typing.cast(typing.Any, anchor), stretch=(col == "what"))
        for i, it in enumerate(items):
            label = ("Folder  " if it["kind"] == "folder" else "Setting  ") + it["path"]
            self.tree.insert("", "end", iid=str(i), values=(CHECKED, label, it["why"],
                                                            fmt_bytes(it["size"]) if it["size"] else ""))
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Button-1>", self._click)
        row = ttk.Frame(body, style="Card.TFrame")
        row.pack(anchor="e", pady=(px(14), 0))
        self.btn = GradientButton(row, text=f"Remove selected ({len(items)})", style="Accent.TButton",
                                  command=self._remove)
        self.btn.pack(side="left")
        GradientButton(row, text="Keep all", command=self._done).pack(side="left", padx=(px(8), 0))
        self.update_idletasks()
        self.geometry(f"+{app.winfo_rootx() + px(120)}+{app.winfo_rooty() + px(120)}")
        set_titlebar_dark(self, app.theme == "dark")
        self.grab_set()

    def _click(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid:
            return
        i = int(iid)
        self.ticked ^= {i}
        self.tree.set(iid, "sel", CHECKED if i in self.ticked else UNCHECKED)
        n = len(self.ticked)
        self.btn.configure(text=f"Remove selected ({n})", state="normal" if n else "disabled")

    def _remove(self):
        chosen = [self.items[i] for i in sorted(self.ticked)]
        self.btn.configure(state="disabled", text="Removing…")
        app = self.app

        def work():
            done = failed = 0
            for it in chosen:
                try:
                    if it["kind"] == "folder":
                        recycle(it["path"])
                        app.log(f"[OK]     Moved to the Recycle Bin: {it['path']}")
                        add_history("Removed a leftover folder", it["path"], "uninstall",
                                    {"type": "recycle", "path": it["path"]})
                    else:
                        backup = remove_registry_key(it["path"])
                        app.log(f"[OK]     Removed {it['path']} (backup: {backup})")
                        add_history("Removed a leftover registry key", it["path"], "uninstall",
                                    {"type": "reg", "file": backup})
                    done += 1
                except Exception as exc:
                    failed += 1
                    app.log(f"[FAILED] {it['path']}: {exc}")
            app.ui(lambda: self._removed(done, failed))
        threading.Thread(target=work, daemon=True).start()

    def _removed(self, done, failed):
        msg = f"{done} leftover{'s' if done != 1 else ''} removed" + (f", {failed} failed - see the log." if failed else ".")
        self.app.status.set(msg)
        if failed:
            messagebox.showwarning("Leftovers", msg, parent=self)
        self._done()

    def _done(self):
        try:
            self.grab_release()
            self.destroy()
        except tk.TclError:
            pass
        if self.on_close:
            self.on_close()


class HistoryDialog(tk.Toplevel):
    """Activity history: everything the app changed, newest first, with Undo where the
    change can be reversed (startup switches, delays, files in the Recycle Bin, removed
    registry keys, skipped versions, schedules)."""

    KIND_NAMES = {"driver": "Drivers", "update": "Updates", "startup": "Startup", "clean": "Cleanup",
                  "uninstall": "Uninstall", "power": "Shutdown", "other": "Other"}

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        c, px = app.c, app.px
        self.title("Activity history")
        self.configure(bg=c["surface"])
        self.transient(app)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        body = ttk.Frame(self, style="Card.TFrame", padding=(px(22), px(18)))
        body.pack(fill="both", expand=True)
        self.head = ttk.Label(body, text="", style="CardText.TLabel", font=(HEAD, 13, "bold"))
        self.head.pack(anchor="w")
        ttk.Label(body, text="What this app changed on your PC, newest first. Pick a line and press Undo to "
                             "reverse it where that's possible.", style="CardMuted.TLabel", wraplength=px(760),
                  justify="left").pack(anchor="w", pady=(px(4), px(12)))
        wrap = ttk.Frame(body, style="Card.TFrame")
        wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(wrap, columns=("when", "what", "area", "undo"), show="headings", height=14,
                                 selectmode="browse")
        for col, text, w, anchor in (("when", "When", 120, "w"), ("what", "What happened", 430, "w"),
                                     ("area", "Area", 100, "w"), ("undo", "Undo", 190, "w")):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=px(w), anchor=typing.cast(typing.Any, anchor), stretch=(col == "what"))
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("done", foreground=c["muted"])
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._selected())
        self.detail = ttk.Label(body, text="", style="CardMuted.TLabel", wraplength=px(760), justify="left")
        self.detail.pack(anchor="w", fill="x", pady=(px(10), 0))
        row = ttk.Frame(body, style="Card.TFrame")
        row.pack(anchor="e", pady=(px(14), 0))
        self.btn = GradientButton(row, text="Undo", style="Accent.TButton", command=self._undo, state="disabled")
        self.btn.pack(side="left")
        GradientButton(row, text="Close", command=self.destroy).pack(side="left", padx=(px(8), 0))
        self.items = []
        self.fill()
        self.update_idletasks()
        self.geometry(f"+{app.winfo_rootx() + px(100)}+{app.winfo_rooty() + px(90)}")
        set_titlebar_dark(self, app.theme == "dark")
        self.focus_set()

    def fill(self):
        self.items = list(reversed(load_history()))
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        now = datetime.datetime.now()
        for i, h in enumerate(self.items):
            dt = datetime.datetime.fromtimestamp(h["t"])
            when = dt.strftime("Today %H:%M" if dt.date() == now.date() else
                               "Yesterday %H:%M" if (now.date() - dt.date()).days == 1 else "%d %b %H:%M")
            u = (h.get("undo") or {}).get("type")
            undo = "Undone" if h["undone"] else UNDO_LABELS.get(u, "-") if u else "-"
            self.tree.insert("", "end", iid=str(i), values=(when, h["title"], self.KIND_NAMES.get(h["kind"], "Other"), undo),
                             tags=("done",) if h["undone"] else ())
        n = len(self.items)
        self.head.configure(text=f"Activity history · {n} change{'s' if n != 1 else ''}" if n
                            else "Activity history")
        if not n:
            self.detail.configure(text="Nothing yet. Installs, updates, clean-ups, removals and startup "
                                       "changes made in this app show up here.")
        if sel and self.tree.exists(sel[0]):
            self.tree.selection_set(sel[0])
        self._selected()

    def _current(self):
        sel = self.tree.selection()
        return self.items[int(sel[0])] if sel else None

    def _selected(self):
        h = self._current()
        if h is None:
            self.btn.configure(state="disabled", text="Undo")
            return
        u = (h.get("undo") or {}).get("type")
        self.detail.configure(text=h["detail"] or h["title"])
        can = bool(u) and not h["undone"]
        self.btn.configure(state="normal" if can else "disabled", text=UNDO_LABELS.get(str(u), "Undo") if can else "Undo")

    def _undo(self):
        h = self._current()
        if h is None or h["undone"] or not h.get("undo"):
            return
        app = self.app
        if app.busy:
            app.status.set("Wait until the current task finishes.")
            return
        if not messagebox.askyesno("Undo", f"{UNDO_LABELS.get(str(h['undo'].get('type')), 'Undo')}?\n\n{h['title']}",
                                   parent=self):
            return
        u = h["undo"]
        if u.get("type") in ("unskip", "power", "restore"):          # these belong to an app page
            self._finish(h, *app.undo_on_page(u))
            return
        self.btn.configure(state="disabled", text="Undoing…")

        def work():
            try:
                ok, msg = undo_history_worker(h)
            except Exception as exc:
                ok, msg = False, str(exc)
            app.ui(lambda: self._finish(h, ok, msg))
        threading.Thread(target=work, daemon=True).start()

    def _finish(self, h, ok, msg):
        app = self.app
        if ok and h["undo"].get("type") != "restore":                # opening System Restore isn't an undo yet
            mark_history_undone(h["t"])
            add_history(f"Undid: {h['title']}", msg if msg != "Done." else "", h["kind"])
            app.log(f"[OK]     Undid: {h['title']}")
            app.status.set(f"Undid: {h['title']}")
            app.after_undo(h["undo"])
        elif not ok:
            app.log(f"[FAILED] Undo of '{h['title']}': {msg}")
        try:
            if self.winfo_exists():
                self.fill()
                if not ok:
                    messagebox.showerror("Undo", f"Couldn't undo it:\n\n{msg}", parent=self)
        except tk.TclError:
            pass


UPDATER_GRADIENT = ("#7c5cff", "#2f8cff")
UPDATER_LOGOS = {"programs": ("#7c5cff", "#2f8cff"), "python": ("#4f8fe0", "#244f91"),
                 "dotnet": ("#a97bff", "#512bd4"), "vcredist": ("#f472b6", "#8b5cf6")}


def paint_updater_tile(p, kind, cx, cy, s, spin=0.0, px=None):
    """The page logo of the Programs, Python, .NET and VC++ pages with painter p: a lit
    gradient tile with a thin light rim, the KIE update ring (turned `spin` degrees
    clockwise) and the page's own symbol. False if the pictures aren't to hand (the
    caller then draws the older logo)."""
    if kind not in UPDATERS_ART or not WelcomePage._art_ready():
        return False
    g0, g1 = UPDATER_LOGOS.get(kind, UPDATER_GRADIENT)
    rad = s * 0.24
    x0, y0, x1, y1 = cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2
    p.rrect_radial(x0, y0, x1, y1, rad, g1, g0, cx - s * 0.12, cy - s * 0.16, 0.35)
    p.rrect(x0, y0, x1, y1, rad, outline=blend(g0, "#ffffff", 0.55), width=max(1.0, s * 0.012))
    R = s * 0.7                                       # the ring's square
    p.sprite(("ring", "ring"), cx - R / 2, cy - R / 2, R, angle=-spin)
    S = s * (0.42 if kind == "dotnet" else 0.37)      # .NET is wide and flat: a bigger square
    p.sprite((kind, "symbol"), cx - S / 2, cy - S / 2, S)
    return True
UPDATER_TABS = {
    "Programs": dict(
        kind="programs", noun=("outdated program", "outdated programs"),
        sub="Update outdated software to get the latest fixes and security patches.",
        good="All your apps are up to date", good_sub="{n} programs that winget tracks are on the latest version.",
        idle="Keep your apps up to date", idle_sub="Check to see which programs have a newer version available.",
        busy_sub="Asking winget which of your programs have newer versions.",
        strip="Updates come from Windows Package Manager (winget) and install silently, one by one.",
        sec_out="Outdated", sec_ok="Up to date",
        none_out="Nothing to update - everything winget tracks is current.",
        none_ok="No other programs found that winget tracks."),
    "Python": dict(
        kind="python", noun=("Python update", "Python updates"),
        sub="Update Python and pip to get the latest bug fixes and security patches.",
        good="Python is up to date", good_sub="{n} Python installs and pip versions checked - all current.",
        idle="Keep Python up to date", idle_sub="Check every Python on this PC against the newest release of its series.",
        busy_sub="Comparing each Python on this PC with the newest release of its series.",
        strip="Python updates install with winget; pip upgrades run inside the Python they belong to.",
        sec_out="Updates available", sec_ok="Up to date",
        none_out="No Python updates available.", none_ok="No Python found on this PC."),
    ".NET": dict(
        kind="dotnet", noun=(".NET update", ".NET updates"),
        eol_noun=(".NET version needs attention", ".NET versions need attention"),
        sub="Versions past end of support no longer get security fixes. Get a supported version from Microsoft.",
        good=".NET is up to date", good_sub="{n} runtimes and SDKs checked.",
        idle="Keep .NET up to date", idle_sub="Check your .NET runtimes and SDKs against Microsoft's latest releases.",
        busy_sub="Comparing your .NET runtimes and SDKs with Microsoft's latest releases.",
        strip="Apps built for an older .NET may still need it - install a supported version rather than removing it.",
        sec_out="Needs attention", sec_ok="Up to date & previews",
        none_out="Nothing needs attention.", none_ok="No .NET found on this PC."),
    "VC++": dict(
        kind="vcredist", noun=("VC++ package to update", "VC++ packages to update"),
        sub="Keep Visual C++ runtimes current so the programs that need them stay secure.",
        good="Visual C++ runtimes are up to date", good_sub="{n} packages checked.",
        idle="Keep Visual C++ runtimes up to date",
        idle_sub="Check your Visual C++ packages against the latest supported versions.",
        busy_sub="Comparing your Visual C++ packages with the latest supported versions.",
        strip="The 2015-2022 package covers 2015 to 2022. Programs still need the older yearly packages - keep them.",
        sec_out="Updates available", sec_ok="Up to date",
        none_out="No VC++ updates available.", none_ok="No Visual C++ packages found."),
}


class UpdaterLogo(tk.Canvas):
    """Big updater logo: gradient app tile with circular update arrows around a download
    arrow, floating dots, and a badge (! updates waiting, check = all current, ... checking)."""

    def __init__(self, parent, app, size=112, kind="programs"):
        self.app, self.px = app, app.px
        self.kind = kind
        self.s = app.px(size)
        # extra room on top so the status badge (which overhangs the tile) is never clipped
        super().__init__(parent, width=int(self.s * 1.5), height=self.s + app.px(30), highlightthickness=0, bd=0)
        self.mood = "unknown"
        self._aa_p = None
        # The update ring turns while the page checks, and slowly while pointed at.
        self.spin, self.hover, self._job, self._last = 0.0, False, None, 0.0
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))

    def set_mood(self, mood):
        if mood != self.mood:
            self.mood = mood
            self.redraw()
            self._kick()

    def _set_hover(self, on):
        self.hover = on
        self._kick()

    def _speed(self):
        """Degrees a second the ring turns now (0: still)."""
        if not windows_animations_on():
            return 0.0
        return 240.0 if self.mood == "busy" else 90.0 if self.hover else 0.0

    def _kick(self):
        if self._job is None and self._speed():
            self._last = time.perf_counter()
            self._job = self.after(30, self._turn)

    def _turn(self):
        self._job = None
        speed = self._speed()
        if not speed:
            return
        try:
            shown = self.winfo_viewable()
        except tk.TclError:
            return                                # destroyed
        now = time.perf_counter()
        if not shown:                             # e.g. checking behind the scan screen: wait
            self._last = now
            self._job = self.after(300, self._turn)
            return
        self.spin = (self.spin + speed * min(0.1, now - self._last)) % 360
        self._last = now
        self.redraw()
        self._job = self.after(30, self._turn)

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px, s = self.px, self.s
        surf = c["surface"]
        self.delete("all")
        self.configure(bg=surf)
        W = int(s * 1.5)
        cx, cy = W / 2, s / 2 + px(22)
        grad = UPDATER_LOGOS.get(self.kind, UPDATER_GRADIENT)
        x0, y0, x1, y1 = cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2
        for dx, dy, r, a in ((-0.66, -0.30, 0.05, 0.75), (-0.66, 0.24, 0.07, 0.45), (0.64, -0.06, 0.045, 0.7),
                             (0.62, 0.34, 0.035, 0.5)):
            rr = s * r
            self.create_oval(cx + dx * s - rr, cy + dy * s - rr, cx + dx * s + rr, cy + dy * s + rr,
                             fill=blend(surf, grad[1], a), outline="")
        g0, g1 = grad
        if self._aa_p is not None and paint_updater_tile(self._aa_p, self.kind, cx, cy, s, self.spin):
            self._badge(c, surf, x1, y0, s, g1)
            return
        n = max(8, int(s / 3))
        for i in range(n):                                   # diagonal-ish gradient: top-left to bottom-right
            self.create_rectangle(x0, y0 + i * s / n, x1, y0 + (i + 1) * s / n + 1,
                                  fill=blend(g0, g1, i / (n - 1)), outline="")
        _corner_masks(self, x0, y0, x1, y1, s * 0.24, surf)
        # soft inner glow
        self.create_oval(cx - s * 0.36, cy - s * 0.36, cx + s * 0.36, cy + s * 0.36,
                         fill=blend(blend(g0, g1, 0.5), "#ffffff", 0.10), outline="")
        # circular update arrows
        r = s * 0.29
        w = max(3, px(4))
        self.create_arc(cx - r, cy - r, cx + r, cy + r, start=20, extent=140, style="arc", outline="#ffffff", width=w)
        self.create_arc(cx - r, cy - r, cx + r, cy + r, start=200, extent=140, style="arc", outline="#ffffff", width=w)
        for ang, sign in ((160, 1), (340, 1)):                # arrow heads at the ends of the arcs
            a = math.radians(ang)
            hx, hy = cx + r * math.cos(a), cy - r * math.sin(a)
            t = a + math.pi / 2 * sign                        # direction of travel (counter-clockwise)
            k = s * 0.09
            self.create_polygon(hx + math.cos(t) * k, hy - math.sin(t) * k,
                                hx + math.cos(t + 2.4) * k, hy - math.sin(t + 2.4) * k,
                                hx + math.cos(t - 2.4) * k, hy - math.sin(t - 2.4) * k,
                                fill="#ffffff", outline="")
        self._symbol(cx, cy, s, g1)
        self._badge(c, surf, x1, y0, s, g1)

    def _symbol(self, cx, cy, s, g1):
        """The tab's own symbol inside the circular update arrows."""
        px = self.px
        aw = max(3, px(4))
        if self.kind == "python":                         # two interlocking blocks, blue + yellow
            t, o = s * 0.17, s * 0.045
            round_rect(self, cx - t - o + s * 0.01, cy - t - o, cx + o * 0.4, cy + o * 0.6, s * 0.05,
                       fill="#ffffff", outline="")
            round_rect(self, cx - o * 0.4, cy - o * 0.6, cx + t + o - s * 0.01, cy + t + o, s * 0.05,
                       fill="#ffd43b", outline="")
            e = s * 0.022
            self.create_oval(cx - t + o * 0.2 - e, cy - t - o * 0.2 - e, cx - t + o * 0.2 + e, cy - t - o * 0.2 + e,
                             fill=g1, outline="")
            self.create_oval(cx + t - o * 0.2 - e, cy + t + o * 0.2 - e, cx + t - o * 0.2 + e, cy + t + o * 0.2 + e,
                             fill=g1, outline="")
        elif self.kind == "dotnet":                       # ".NET"
            self.create_text(cx, cy, text=".NET", fill="#ffffff", font=(HEAD, max(9, int(s / px(9.5))), "bold"))
        elif self.kind == "vcredist":                     # hexagon with C++
            r = s * 0.2
            pts = []
            for k in range(6):
                a = math.radians(60 * k - 30)
                pts += [cx + r * math.cos(a), cy + r * math.sin(a)]
            self.create_polygon(pts, fill="", outline="#ffffff", width=max(2, px(2.6)), joinstyle="round")
            self.create_text(cx, cy, text="C++", fill="#ffffff", font=(HEAD, max(8, int(s / px(12))), "bold"))
        else:                                             # programs: download arrow into a tray
            self.create_line(cx, cy - s * 0.15, cx, cy + s * 0.07, fill="#ffffff", width=aw, capstyle="round")
            self.create_line(cx - s * 0.08, cy - s * 0.01, cx, cy + s * 0.08, cx + s * 0.08, cy - s * 0.01,
                             fill="#ffffff", width=aw, capstyle="round", joinstyle="round")
            self.create_line(cx - s * 0.13, cy + s * 0.08, cx - s * 0.13, cy + s * 0.14, cx + s * 0.13, cy + s * 0.14,
                             cx + s * 0.13, cy + s * 0.08, fill="#ffffff", width=aw, capstyle="round", joinstyle="round")

    def _badge(self, c, surf, x1, y0, s, g1):
        px = self.px
        br = s * 0.15
        bx, by = x1 - s * 0.06, y0 + s * 0.06
        col = {"warn": c["warn"], "good": c["good"], "bad": c["bad"]}.get(self.mood, "#ffffff")
        self.create_oval(bx - br - px(3), by - br - px(3), bx + br + px(3), by + br + px(3), fill=surf, outline="")
        self.create_oval(bx - br, by - br, bx + br, by + br, fill=col, outline="")
        if self.mood == "good":
            self.create_line(bx - br * 0.45, by, bx - br * 0.1, by + br * 0.38, bx + br * 0.5, by - br * 0.35,
                             fill="#ffffff", width=max(2, px(3)), capstyle="round", joinstyle="round")
        elif self.mood in ("warn", "bad"):
            self.create_text(bx, by, text="!", fill="#ffffff", font=(HEAD, 13, "bold"))
        elif self.mood == "busy":
            for k in (-1, 0, 1):
                self.create_oval(bx + k * br * 0.45 - px(2), by - px(2), bx + k * br * 0.45 + px(2), by + px(2),
                                 fill=g1, outline="")
        else:
            self.create_text(bx, by, text="?", fill=g1, font=(HEAD, 12, "bold"))


class UpdaterList(DragScrollbar, tk.Canvas):
    """Outdated programs (tick box, icon, versions, Update / menu button) and, below them,
    the programs that are up to date. Only visible rows are drawn."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self.offset, self.hover = 0, None
        self.rows, self.total_h = [], 0
        self.font = tkfont.Font(family=FONT, size=10, weight="bold")
        self.small = tkfont.Font(family=FONT, size=9)
        self._imgs, self._hits = {}, []
        self._sb_init()
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def rebuild(self):
        px, tab = self.px, self.tab
        rows, y = [], 0
        out = tab._visible_out()                         # (not hidden, not a skipped version)
        rows.append({"t": "sec", "key": "out", "label": tab.cfg["sec_out"], "n": len(out), "y": y, "h": px(46)})
        y += px(46)
        if out:
            for r in out:
                rows.append({"t": "out", "r": r, "y": y, "h": px(68)})
                y += px(68)
        else:
            rows.append({"t": "note", "text": ("Checking…" if tab.checking else
                                               tab.cfg["none_out"] if tab.checked else "Not checked yet."),
                         "y": y, "h": px(58)})
            y += px(58)
        rows.append({"t": "sec", "key": "ok", "label": tab.cfg["sec_ok"], "n": len(tab.current), "y": y, "h": px(46)})
        y += px(46)
        for r in tab.current:
            rows.append({"t": "ok", "r": r, "y": y, "h": px(62)})
            y += px(62)
        if not tab.current:
            rows.append({"t": "note", "text": "Checking…" if tab.checking else
                         tab.cfg["none_ok"] if tab.checked else "",
                         "y": y, "h": px(58)})
            y += px(58)
        self.rows, self.total_h = rows, y + px(6)
        self.offset = max(0, min(self.offset, self.total_h - self.winfo_height()))
        self.redraw()

    def _content_h(self):
        return self.total_h

    # ---- input ---------------------------------------------------------------------------
    def _wheel(self, e):
        H = self.winfo_height()
        self.offset = max(0, min(max(0, self.total_h - H), self.offset - (e.delta / 120) * self.px(62) * 2))
        self.redraw()

    def _row_at(self, y):
        y += self.offset
        for i, r in enumerate(self.rows):
            if r["y"] <= y < r["y"] + r["h"]:
                return i
        return None

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None and self.rows[i]["t"] in ("out", "sec") else "")
            self.redraw()

    def _motion(self, e):
        if self._sb_drag is not None:
            return
        self._set_hover(None if self._sb_set_hover(e.x) else self._row_at(e.y))

    def _click(self, e):
        if self._sb_press(e):
            return
        tab = self.tab
        for kind, (x0, y0, x1, y1), r in self._hits:          # Update / menu buttons first
            if x0 <= e.x <= x1 and y0 <= e.y <= y1:
                if kind == "update":
                    tab.start_update([r])
                elif kind == "menu":
                    tab.row_menu(r, e.x_root, e.y_root)
                elif kind == "download":
                    tab.open_download(r)
                return
        i = self._row_at(e.y)
        if i is None:
            return
        row = self.rows[i]
        if row["t"] == "sec" and row["key"] == "out":
            tab.toggle_all()
        elif row["t"] == "out":
            tab.toggle(row["r"])

    # ---- drawing ------------------------------------------------------------------------
    def _fit(self, text, width, font):
        return UninstallList._fit(self, text, width, font)

    def _icon(self, r, x, cy, s, bg, c):
        rgba = self.tab.icons.get(r["key"])
        if rgba:
            key = (r["key"], bg)
            img = self._imgs.get(key)
            if img is None:
                img = rgba_to_photo(self, rgba, self.tab.icon_px, bg)
                self._imgs[key] = img
            self.create_image(x, cy, image=img, anchor="w")
            return
        col = _TILE_COLOURS[sum(map(ord, r["name"])) % len(_TILE_COLOURS)]
        round_rect(self, x, cy - s / 2, x + s, cy + s / 2, s * 0.24, fill=col, outline="")
        first = next((ch for ch in r["name"] if ch.isalnum()), "?")
        self.create_text(x + s / 2, cy, text=first.upper(), fill="#ffffff",
                         font=(HEAD, max(8, int(s / self.px(2.6))), "bold"))

    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        surf = c["surface"]
        self.configure(bg=surf)
        W, H = self.winfo_width(), self.winfo_height()
        self._hits = []
        if W < 200:
            return
        off = self.offset
        band = blend(surf, c["bg"], 0.45)
        line = blend(surf, c["border"], 0.55)
        x_mid = max(px(330), W * 0.50)
        btn_w, arr_w, btn_h = px(96), px(34), px(36)
        right = W - px(22)
        for i, row in enumerate(self.rows):
            y0 = row["y"] - off
            if y0 > H or y0 + row["h"] < 0:
                continue
            cy = y0 + row["h"] / 2
            t = row["t"]
            hov = i == self.hover
            if t == "sec":
                self.create_rectangle(0, y0, W, y0 + row["h"], fill=band, outline="")
                tx = px(22)
                if row["key"] == "out" and tab._selectable():
                    draw_tick_box(self, px(20), cy, px(17), tab.all_state(), c, px)
                    tx = px(52)
                self.create_text(tx, cy, text=f"{row['label']} ({row['n']})", anchor="w", fill=c["text"],
                                 font=(FONT, 10, "bold"))
                continue
            if t == "note":
                self.create_text(px(24), cy, text=row["text"], anchor="w", fill=c["muted"], font=(FONT, 10))
                continue
            r = row["r"]
            if hov and t == "out":
                self.create_rectangle(0, y0, W, y0 + row["h"], fill=blend(surf, c["text"], 0.04), outline="")
            bg_here = blend(surf, c["text"], 0.04) if (hov and t == "out") else surf
            self.create_line(px(18), y0 + row["h"], W - px(18), y0 + row["h"], fill=line)
            s = tab.icon_px
            if t == "out":
                if r["selectable"]:
                    draw_tick_box(self, px(20), cy, px(17), "on" if r["key"] in tab.ticked else "off", c, px)
                ix = px(52)
            else:
                ix = px(22)
            self._icon(r, ix, cy, s, bg_here, c)
            tx = ix + s + px(14)
            name_w = x_mid - tx - px(20)
            self.create_text(tx, cy - px(10), text=self._fit(r["name"], name_w, self.font), anchor="w",
                             fill=c["text"], font=self.font)
            sub = r.get("publisher") or (r.get("note") or "").split(". ")[0]
            self.create_text(tx, cy + px(11), text=self._fit(sub, name_w, self.small),
                             anchor="w", fill=c["muted"], font=self.small)
            if t == "out":
                st = r["status"]
                if st == "update":
                    self.create_text(x_mid, cy - px(10), anchor="w", fill=c["muted"], font=self.small,
                                     text="New version:")
                    self.create_text(x_mid + self.small.measure("New version: "), cy - px(10), anchor="w",
                                     fill=c["good"], font=(FONT, 9, "bold"), text=r["latest"])
                    self.create_text(x_mid, cy + px(11), anchor="w", fill=c["muted"], font=self.small,
                                     text=f"Current version: {r['installed']}")
                else:
                    label = {"eol": "End of support - no more security fixes", "unknown": "Couldn't identify this package",
                             "manual": "Can't be updated automatically"}.get(st, st)
                    self.create_text(x_mid, cy - px(10), anchor="w", fill=c["muted"], font=self.small,
                                     text=f"Current version: {r['installed']}")
                    self.create_text(x_mid, cy + px(11), anchor="w", fill=c["warn"], font=(FONT, 9, "bold"),
                                     text=self._fit(label, right - x_mid - btn_w - arr_w - px(20), self.small))
                bx1, by0 = right, cy - btn_h / 2
                if not r["selectable"]:
                    url = tab.download_url(r)
                    if url and tab.enabled:                   # outlined Download button
                        dx0 = bx1 - btn_w - arr_w
                        round_rect(self, dx0, by0, bx1, by0 + btn_h, px(9), fill=surf, outline=c["accent"],
                                   width=max(1, px(1.5)))
                        self.create_text((dx0 + bx1) / 2, cy, text="Download", fill=c["accent"], font=(FONT, 10, "bold"))
                        self._hits.append(("download", (dx0, by0, bx1, by0 + btn_h), r))
                    elif not url:
                        self.create_text(bx1, cy, text="Check by hand", anchor="e", fill=c["muted"],
                                         font=(FONT, 9, "bold"))
                    continue
                bx0 = bx1 - btn_w - arr_w
                dis = not tab.enabled
                fill = blend(surf, c["muted"], 0.35) if dis else c["accent"]
                round_rect(self, bx0, by0, bx1, by0 + btn_h, px(9), fill=fill, outline="")
                self.create_line(bx1 - arr_w, by0 + px(7), bx1 - arr_w, by0 + btn_h - px(7),
                                 fill=blend(fill, "#ffffff", 0.35))
                self.create_text(bx0 + btn_w / 2, cy, text="Update", fill="#ffffff", font=(FONT, 10, "bold"))
                ax = bx1 - arr_w / 2
                self.create_polygon(ax - px(5), cy - px(2), ax + px(5), cy - px(2), ax, cy + px(4),
                                    fill="#ffffff", outline="")
                if not dis:
                    self._hits.append(("update", (bx0, by0, bx1 - arr_w, by0 + btn_h), r))
                    self._hits.append(("menu", (bx1 - arr_w, by0, bx1, by0 + btn_h), r))
            else:
                self.create_text(x_mid, cy, anchor="w", fill=c["muted"], font=self.small,
                                 text=f"Current version: {r['installed']}")
                if r["status"] != "ok":                       # previews / info rows: no green tick
                    pre = re.search(r"(?i)-(rc|preview|alpha|beta)", r["installed"] or "")
                    self.create_text(right, cy, text="Preview" if pre else "No newer release", anchor="e",
                                     fill=c["muted"], font=(FONT, 10, "bold"))
                    continue
                self.create_text(right, cy, text="Up to date", anchor="e", fill=c["good"], font=(FONT, 10, "bold"))
                tw = self.font.measure("Up to date")
                ccx = right - tw - px(16)
                self.create_oval(ccx - px(8), cy - px(8), ccx + px(8), cy + px(8), fill=blend(surf, c["good"], 0.2),
                                 outline="")
                self.create_line(ccx - px(4), cy, ccx - px(1), cy + px(3), ccx + px(4), cy - px(3), fill=c["good"],
                                 width=max(2, px(1.8)), capstyle="round", joinstyle="round")
        self._sb_draw(c, W, H)


class ProgramsTab(ttk.Frame):
    """App updater (winget): a header with the updater logo and Update Now, then outdated
    programs (each with its own Update button) separated from the ones already up to date."""

    def __init__(self, app, parent, title="Programs", checker=None, blurb="", default_url=None,
                 url_label="Open download page", **_ignored):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(10), 0, 0))
        self.app, self.label = app, title
        self.checker, self.default_url, self.url_label = checker, default_url, url_label
        self.cfg = UPDATER_TABS.get(title, UPDATER_TABS["Programs"])
        self.enabled = True
        self.checked = self.checking = False
        self.outdated, self.current, self.note = [], [], ""
        self.ticked, self.hidden = set(), set()
        # versions the user chose to skip, remembered between runs: row key -> skipped version
        self.skips = app.settings.setdefault("skip", {}).setdefault(title, {})
        # apps whose updates are ignored altogether (until the user stops ignoring them): key -> name
        self.ignores = app.settings.setdefault("ignore", {}).setdefault(title, {})
        self.icons = {}
        self.icon_px = px(22)
        self.last_check = 0
        self._auto_done = False
        self._icon_job = None

        # ---- the results panel (as in the mockup) ----
        self.view, self.sel_key = 0, None                 # tab: 0 updates, 1 up to date, 2 skipped
        self.panel = ResultsPanel(self, app, self, self.cfg.get("panel", f"{title} updates"), self._tabs(),
                                  placeholder="Search " + (title if title in (".NET", "VC++") else title.lower()),
                                  cols=[("Current version", "cur", 120), ("New version", "new", 120),
                                        ("Importance", "imp", 140)])
        self.panel.pack(fill="both", expand=True)
        self.list = self.panel.list

        self.menu = tk.Menu(self, tearoff=0)
        self.refresh()
        # The scan screen (a bubble with this page's logo) covers the page until a check has run.
        self._steps, self._cancel = {}, threading.Event()
        self.orb = PackageScanOrb(self)
        self.orb.place(x=0, y=0, relwidth=1, relheight=1)
        self.orb.kick()

    # ---- state ---------------------------------------------------------------------------
    def download_url(self, r):
        return "" if r["status"] == "unknown" else (r.get("url") or self.default_url or "")

    def open_download(self, r):
        url = self.download_url(r)
        if url:
            webbrowser.open(url)
            self.app.status.set(f"Opened the download page for {r['name']}.")

    def _is_skipped(self, r):
        """Skipped until something newer than the skipped version is offered."""
        s = self.skips.get(r.get("key"))
        if not s:
            return False
        latest = r.get("latest") or "-"
        return latest == s or (vkey(latest) != (0, 0, 0, 0) and vkey(latest) <= vkey(s))

    def _set_aside(self, r):
        """Skipped (this version) or ignored (every update): shown on the Skipped & Ignored tab."""
        return r.get("key") in self.ignores or self._is_skipped(r)

    def _visible_out(self):
        return [r for r in self.outdated if r["key"] not in self.hidden and not self._set_aside(r)]

    def _visible_current(self):
        return [r for r in self.current if r["key"] not in self.ignores]

    def _counts(self):
        """(updates, versions past support) among what's shown (skipped and ignored ones don't count)."""
        out = [r for r in self.outdated if not self._set_aside(r)]
        return (sum(1 for r in out if r["status"] == "update"), sum(1 for r in out if r["status"] == "eol"))

    def _badge(self, err=False):
        n_up, n_eol = self._counts()
        n_att = n_up + n_eol
        self.app.set_nav_badge(self, "!" if err else str(n_att) if n_att else "✓",
                               "bad" if err else "warn" if n_att else "good")

    def _skip(self, r):
        """Skip this version: hidden from now on, until a newer one is offered."""
        self.skips[r["key"]] = r.get("latest") or "-"
        self.ticked.discard(r["key"])
        save_settings(self.app.settings)
        add_history(f"Skipped {r['name']} {r.get('latest', '')}".strip(), self.label, "update",
                    {"type": "unskip", "page": self.label, "key": r["key"]})
        self.app.status.set(f"Skipping {r['name']} {r.get('latest', '')}. "
                            "It shows again when a newer version comes out.")
        self._after_skip_change()

    def _unskip(self, keys):
        for k in keys:
            self.skips.pop(k, None)
        save_settings(self.app.settings)
        self._after_skip_change()

    def _ignore(self, r):
        """Ignore every update of this app: it moves to Skipped & Ignored until it's let back."""
        self.ignores[r["key"]] = r["name"]
        self.skips.pop(r["key"], None)
        self.ticked.discard(r["key"])
        save_settings(self.app.settings)
        self.app.status.set(f"Ignoring updates for {r['name']}. Find it under Skipped & Ignored.")
        self._after_skip_change()

    def _unignore(self, keys):
        for k in keys:
            self.ignores.pop(k, None)
        save_settings(self.app.settings)
        self._after_skip_change()

    def _after_skip_change(self):
        if self.checked:
            n_up, _n_eol = self._counts()
            self.app.dash_record("pkg:" + self.label, updates=n_up, items=len(self.outdated) + len(self.current),
                                 err=False)
            self._badge()
        self.refresh()

    def _skipped_menu(self, e):
        """The skipped versions, each of which can be offered again."""
        c, m = self.app.c, self.menu
        m.delete(0, "end")
        m.configure(bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                    activeforeground=c["accent_text"], bd=0, font=(FONT, 10))
        names = {r["key"]: r["name"] for r in self.outdated + self.current}
        for key, ver in sorted(self.skips.items(), key=lambda kv: names.get(kv[0], kv[0]).lower()):
            name = names.get(key) or key.split("|", 1)[-1]
            m.add_command(label=f"Stop skipping {name} {ver}", command=lambda k=key: self._unskip([k]))
        if len(self.skips) > 1:
            m.add_separator()
            m.add_command(label="Stop skipping all", command=lambda: self._unskip(list(self.skips)))
        m.tk_popup(e.x_root, e.y_root)

    def _selectable(self):
        return [r for r in self._visible_out() if r["selectable"]]

    def all_state(self):
        sel = self._selectable()
        k = sum(1 for r in sel if r["key"] in self.ticked)
        return "off" if not k else "on" if k == len(sel) else "part"

    def toggle(self, r):
        if not self.enabled or not r["selectable"]:
            return
        self.ticked ^= {r["key"]}
        self.refresh()

    def toggle_all(self):
        if not self.enabled:
            return
        sel = self._selectable()
        if self.all_state() == "on":
            self.ticked -= {r["key"] for r in sel}
        else:
            self.ticked |= {r["key"] for r in sel}
        self.refresh()

    def row_menu(self, r, x, y):
        c = self.app.c
        m = self.menu
        m.delete(0, "end")
        m.configure(bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                    activeforeground=c["accent_text"], bd=0, font=(FONT, 10))
        if r["selectable"]:
            m.add_command(label=f"Update {r['name']}", command=lambda: self.start_update([r]))
        if self.download_url(r):
            m.add_command(label="Open download page", command=lambda: self.open_download(r))
        if r["id"] and not r.get("cmd") and " " not in r["id"] and "\\" not in r["id"]:
            m.add_command(label="Copy winget command", command=lambda: self._copy_cmd(r))
        m.add_separator()
        m.add_command(label="Hide until next check", command=lambda: self._hide(r))
        if r.get("status") in ("update", "eol") and (r.get("latest") or "-") != "-":
            m.add_command(label=f"Skip version {r['latest']}", command=lambda: self._skip(r))
        m.tk_popup(x, y)

    def _open_site(self, r):
        """The maker's page from the program's own entry, else a web search for its latest version."""
        url = r.get("site") or ("https://www.bing.com/search?q=" +
                                urllib.parse.quote_plus(f"{clean_app_name(r['name'])} latest version download"))
        webbrowser.open(url)
        self.app.status.set(f"Opened {'the maker' + chr(39) + 's site' if r.get('site') else 'a web search'} "
                            f"for {r['name']}.")

    def _copy_cmd(self, r):
        self.clipboard_clear()
        self.clipboard_append(f'winget upgrade --id "{r["id"]}" --exact')
        self.app.status.set(f"Copied the winget command for {r['name']}.")

    def _hide(self, r):
        self.hidden.add(r["key"])
        self.ticked.discard(r["key"])
        self.refresh()

    # ---- the results panel's questions (see ResultsPanel) ---------------------------------------
    STATUS_TEXT = PackageTab.STATUS_TEXT
    GROUPS = (("update", "down"), ("eol", "alert"), ("manual", "link"), ("unknown", "eye"), ("info", "eye"))

    def _tabs(self):
        return [("Outdated", "down", len(self._visible_out()) if self.checked else None),
                ("Up to date", "tick", sum(1 for r in self._visible_current() if r.get("status") != "untracked")
                 if self.checked else None),
                ("Skipped & Ignored", "skip", len(self._aside_keys()))]

    def _aside_keys(self):
        return set(self.skips) | set(self.ignores)

    def _row(self, r):
        latest = r.get("latest") or "-"
        st = r.get("status")
        note = r.get("note") or ""
        sub = " \u00b7 ".join(b for b in (r.get("publisher") or "", note) if b)
        if self.view == 0 and st in ("update", "eol"):
            n, word = update_importance(r.get("installed"), latest, st)
            new, imp = (latest if latest != "-" else "\u2014"), ("dots", n, word.split(" (")[0])
        else:
            new = ("Not checked" if st == "untracked" else "Up to date" if self.view == 1 else
                   (latest if latest != "-" else self.STATUS_TEXT.get(st, "")))
            imp = ""
        return {"key": r["key"], "title": r["name"], "sub": sub,
                "cols": {"cur": r.get("installed") or "\u2014", "new": new, "imp": imp},
                "img": self.icons.get(r["key"]), "img_px": self.icon_px, "more": True,
                "tick": ("on" if r["key"] in self.ticked else "off") if (self.view == 0 and r["selectable"]) else None}

    def _name_of(self, key):
        r = self._find(key)
        return r["name"] if r else self.ignores.get(key) or key.split("|", 1)[-1]

    def _find(self, key):
        return next((r for r in self.outdated + self.current if r["key"] == key), None)

    def rp_groups(self):
        if self.view == 2:
            def aside(k, sub, new):
                r = self._find(k)
                return {"key": k, "title": self._name_of(k), "sub": sub, "tick": None,
                        "cols": {"cur": (r or {}).get("installed") or "\u2014", "new": new,
                                 "imp": "Skipped" if "Skipping" in sub else "Ignored"},
                        "img": self.icons.get(k), "img_px": self.icon_px, "more": True}
            skipped = [aside(k, "Skipping this version", v) for k, v in self.skips.items() if k not in self.ignores]
            ignored = [aside(k, "All updates ignored", ((self._find(k) or {}).get("latest") or "\u2014"))
                       for k in self.ignores]
            out = []
            for gkey, name, icon, rows in (("skipped", "Skipped versions", "skip", skipped),
                                           ("ignored", "Ignored apps", "hide", ignored)):
                if rows:
                    rows.sort(key=lambda d: d["title"].lower())
                    out.append({"key": gkey, "name": name, "icon": icon, "count": f"{len(rows)}", "tick": None,
                                "rows": rows})
            return out
        if self.view == 1:
            vis = sorted(self._visible_current(), key=lambda r: r["name"].lower())
            out = []
            for gkey, name, icon, rs in (
                    ("ok", self.cfg.get("sec_ok", "Up to date"), "tick", [r for r in vis if r.get("status") != "untracked"]),
                    ("untracked", "Not in any catalog (can't be compared)", "eye",
                     [r for r in vis if r.get("status") == "untracked"])):
                if rs:
                    out.append({"key": gkey, "name": name, "icon": icon, "tick": None,
                                "count": f"{len(rs)} item{'s' if len(rs) != 1 else ''}",
                                "rows": [self._row(r) for r in rs]})
            return out
        out = []
        vis = self._visible_out()
        for st, icon in self.GROUPS:
            rs = [r for r in vis if r.get("status") == st]
            if not rs:
                continue
            name = {"update": self.cfg.get("sec_out", "Updates available"), "eol": "Past end of support",
                    "manual": "Update manually", "unknown": "Couldn't compare", "info": "Info"}[st]
            sel = [r for r in rs if r["selectable"]]
            k = sum(1 for r in sel if r["key"] in self.ticked)
            tick = None if not sel else "on" if k == len(sel) else "part" if k else "off"
            out.append({"key": st, "name": name, "icon": icon, "count": f"{len(rs)}", "tick": tick,
                        "rows": [self._row(r) for r in sorted(rs, key=lambda r: r["name"].lower())]})
        return out

    def rp_all(self):
        if self.view == 0 and self._selectable():
            return self.all_state(), "Software"
        if not self.checked and self.view != 2:
            return None, "Not checked yet"
        return None, "Software"

    def rp_selected(self):
        return self.sel_key

    def rp_tick(self, key):
        r = self._find(key)
        if r:
            self.toggle(r)

    def rp_tick_group(self, gkey):
        if not self.enabled:
            return
        rs = [r for r in self._selectable() if r.get("status") == gkey]
        if all(r["key"] in self.ticked for r in rs):
            self.ticked -= {r["key"] for r in rs}
        else:
            self.ticked |= {r["key"] for r in rs}
        self.refresh()

    def rp_tick_all(self):
        self.toggle_all()

    def rp_switch(self, key):
        pass

    def rp_select(self, key):
        """A row opens its update's details (the table has no side pane)."""
        self.rp_more(key)

    def rp_menu(self, key, x, y):
        r = self._find(key)
        if r and self.view == 0:
            self.row_menu(r, x, y)

    def rp_rescan(self):
        self.start_check()

    def rp_busy(self):
        return self.checking or not self.enabled or self.app.busy

    def rp_empty(self):
        if not self.checked:
            return "Check to see what's out of date."
        return {0: self.cfg.get("none_out", "Nothing to update."), 1: self.cfg.get("none_ok", "Nothing here."),
                2: "Nothing skipped or ignored. Press \u22ef on an update to skip it or ignore its app."}[self.view]

    def rp_detail(self):
        key = self.sel_key
        if not key:
            return None
        if self.view == 2:
            if key in self.ignores:
                return {"icon": "hide", "title": self._name_of(key), "sub": "Updates ignored",
                        "text": "Updates for this app aren't shown or counted. Stop ignoring it to see them again.",
                        "buttons": [("Stop ignoring", "refresh", lambda: (self._unignore([key]), self._deselect()))]}
            if key not in self.skips:
                return None
            return {"icon": "skip", "title": self._name_of(key), "sub": "Skipped version",
                    "right": self.skips[key],
                    "text": "This version is hidden from the updates list. It shows again when a newer one comes "
                            "out, or straight away if you stop skipping it.",
                    "buttons": [("Stop skipping", "refresh", lambda: (self._unskip([key]), self._deselect()))]}
        r = self._find(key)
        if r is None:
            return None
        st = r.get("status")
        latest = r.get("latest") or "-"
        kv = [("Installed version", r.get("installed") or "-")]
        if latest != "-":
            kv.append(("Newest version", latest))
        kv.append(("Status", self.STATUS_TEXT.get(st, st or "-")))
        if r.get("id"):
            kv.append(("Package ID", r["id"]))
        btns = []
        if self.view == 0:
            if r["selectable"]:
                btns.append((f"Update {r['name']}" if len(r["name"]) < 22 else "Update", "down",
                             lambda: self.start_update([r])))
            if self.download_url(r):
                btns.append(("Open download page", "link", lambda: self.open_download(r)))
            if r["id"] and not r.get("cmd") and " " not in r["id"] and "\\" not in r["id"]:
                btns.append(("Copy winget command", "copy", lambda: self._copy_cmd(r)))
        elif st == "untracked":
            btns.append(("Open the maker's site" if r.get("site") else "Search the web", "link",
                         lambda: self._open_site(r)))
            if st in ("update", "eol") and latest != "-":
                btns.append((f"Skip {latest}", "skip", lambda: (self._skip(r), self._deselect())))
            btns.append(("Ignore updates", "hide", lambda: (self._ignore(r), self._deselect())))
            btns.append(("Hide until next check", "hide", lambda: (self._hide(r), self._deselect())))
        icon = dict(self.GROUPS).get(st, "tick")
        return {"icon": icon, "title": r["name"], "sub": self.STATUS_TEXT.get(st, ""),
                "tag": (("Update available", "good") if st == "update" else ("Past end of support", "warn") if st == "eol"
                        else (self.STATUS_TEXT.get(st, "Up to date"), "muted")),
                "text": r.get("note") or "", "kv": kv, "buttons": btns}

    def _deselect(self):
        self.sel_key = None
        self.refresh()

    def rp_more(self, key):
        """The round "..." button: the update's details, with Skip update / Ignore updates."""
        r = self._find(key)
        if self.view == 2 or r is None:
            ignored = key in self.ignores
            rows = [("Status", "All updates ignored" if ignored else f"Skipping version {self.skips.get(key, '')}")]
            if r is not None:
                rows = [("Current version", r.get("installed") or "-")] + rows + \
                       [("Last updated", short_date(r.get("date")) or "\u2014")]
            UpdateInfoDialog(self.app, self._name_of(key), rows,
                             [("Stop ignoring" if ignored else "Stop skipping", "primary",
                               (lambda: self._unignore([key])) if ignored else (lambda: self._unskip([key]))),
                              ("Close", "outline", None)])
            return
        st = r.get("status")
        latest = r.get("latest") or "-"
        rows = [("Current version", r.get("installed") or "-")]
        btns = []
        if st == "untracked":
            rows += [("Available version", "Can't be compared"), ("Last updated", short_date(r.get("date")) or "\u2014")]
            UpdateInfoDialog(self.app, r["name"], rows,
                             [("Open the maker's site" if r.get("site") else "Search the web", "primary",
                               lambda: self._open_site(r)), ("Close", "outline", None)])
            return
        if self.view == 0 and st in ("update", "eol"):
            n, word = update_importance(r.get("installed"), latest, st)
            rows += [("Available version", latest if latest != "-" else "\u2014"), ("Importance", ("dots", n, word))]
            if latest != "-":
                btns.append(("Skip update", "primary", lambda: self._skip(r)))
        else:
            rows.append(("Available version", "Up to date" if self.view == 1 else
                         (latest if latest != "-" else self.STATUS_TEXT.get(st, "\u2014"))))
        rows.append(("Last updated", short_date(r.get("date")) or "\u2014"))
        btns.append(("Ignore updates", "primary", lambda: self._ignore(r)))
        btns.append(("Close", "outline", None))
        UpdateInfoDialog(self.app, r["name"], rows, btns)

    def rp_intro(self):
        cfg = self.cfg
        return ("down", cfg["idle"], cfg["sub"], cfg["strip"])

    def rp_footer(self):
        k = sum(1 for r in self._selectable() if r["key"] in self.ticked)
        ready = self.enabled and not self.checking
        if self.checking:
            note = self.cfg["busy_sub"]
        elif self.last_check:
            note = f"Last checked {dash_ago(self.last_check)}. {self.cfg['strip']}"
        else:
            note = self.cfg["strip"]
        return (note, f"{k} selected" if self.view == 0 and self._selectable() else "",
                ("Check again" if self.checked else "Check", ready),
                (f"Update {k}" if k else "Update", bool(ready and k and self.view == 0)))

    def rp_secondary(self):
        self.start_check()

    def rp_primary(self):
        self.update_now()

    def rp_tab(self, i):
        self.view, self.sel_key = i, None
        self.panel.list.top = 0.0
        self.refresh()

    def refresh(self):
        cfg = self.cfg
        out = self._visible_out()
        n_up = sum(1 for r in out if r["status"] == "update")
        n_eol = sum(1 for r in out if r["status"] == "eol")
        n = n_up or n_eol                                  # updates first; else versions past support
        if self.sel_key and self._find(self.sel_key) is None and self.sel_key not in self._aside_keys():
            self.sel_key = None
        self.panel.set_tabs(self._tabs(), self.view)
        self.panel.refresh()
        _unused = (cfg, n)

    def set_enabled(self, enabled):
        self.enabled = enabled
        self.refresh()

    def configure_tags(self, c):
        self.panel.apply_colors(c)
        if hasattr(self, "orb"):
            self.orb._draw()

    # ---- check -----------------------------------------------------------------------------
    def start_check(self):
        if self.app.busy or self.checking:
            return
        self._auto_done = True
        self.checking = True
        self.app.set_nav_badge(self, "…", "muted")
        self.app._set_busy(True, f"Checking {self.label}... this can take a minute.")
        self.refresh()
        self._steps, self._cancel = {}, threading.Event()   # step results for the scan screen; Abort Scan
        self.orb.begin_scan()
        self.app.run_task(self._check_worker, (self._cancel,))

    def _step(self, key, text, kind=None):
        if not self._cancel.is_set():
            self._steps[key] = (text, kind)

    def _check_worker(self, cancel):
        self.app.log(f"Checking {self.label}...")
        try:
            untracked, self._deep_progress = [], None
            if self.label == "Programs":
                out, cur, note, untracked = check_programs_full()
            else:                                         # Python / .NET / VC++ checkers
                rows, note = self.checker()
                order = {"update": 0, "eol": 1, "manual": 2, "unknown": 3}
                out = sorted((r for r in rows if r["status"] in order), key=lambda r: order[r["status"]])
                cur = [r for r in rows if r["status"] not in order]
            n_up = sum(1 for r in out if r["status"] == "update")
            n_eol = sum(1 for r in out if r["status"] == "eol")
            text, kind = ((f"{n_up} update{'s' if n_up != 1 else ''} found", "warn") if n_up else
                          (f"{n_eol} past support", "warn") if n_eol else ("all current", "good"))
            self.app.ui(lambda: self._step("check", text, kind))
            if cancel.is_set():
                self.app.ui(self._check_aborted)
                return
            err = None
            try:
                progs = read_installed_programs()
            except Exception:
                progs = []
            match_installed(out + cur, progs)
            n_all = len(out) + len(cur)
            self.app.ui(lambda: self._step("match", f"{n_all} checked"))
            if untracked:
                self.app.log(f"Searching deeper: {len(untracked)} programs winget can't compare...")

                def progress(done, total):
                    self._deep_progress = (done, total)
                    self.app.ui(lambda: self.app.status.set(
                        f"Searching deeper for newer versions... {done} of {total}"))
                found, unchecked = deep_search_programs(untracked, progs, progress=progress, cancel=cancel)
                if cancel.is_set():
                    self.app.ui(self._check_aborted)
                    return
                match_installed(found + unchecked, progs)
                out += found
                cur += unchecked
                for r in found:
                    self.app.log(f"Deeper search: {r['name']} {r['installed']} -> {r['latest']} ({r['found']})")
                k = len(found)
                self.app.ui(lambda: self._step("deep", f"{k} more found" if k else "nothing more",
                                                "warn" if k else "good"))
        except Exception as exc:
            out, cur, note, err = [], [], "", str(exc)
            self.app.ui(lambda: self._step("check", "error", "bad"))
            self.app.ui(lambda: self._step("match", "skipped", "bad"))
        if err:
            self.app.log(f"ERROR: Programs check failed: {err}")
        if cancel.is_set():
            self.app.ui(self._check_aborted)
            return
        self.app.ui(lambda: self._check_done(out, cur, note, err))

    def abort_check(self):
        """Abort Scan. The check only reads, so nothing needs undoing. A winget or download
        check can't be interrupted, so the screen goes back to the start at once and the check
        ends (its results dropped) when that call returns."""
        if self.orb.mode != "scan" or self._cancel.is_set():
            return
        self._cancel.set()
        self.app.log(f"{self.label} check aborted.")
        self.orb.abort()
        if self.checking:
            self.app.status.set("Stopping the check... (waiting for it to answer)")
        else:                                  # the check had finished; only the animation ran
            self._reset()
            self.app.status.set("Check aborted. Nothing was changed.")

    def _check_aborted(self):
        """The worker noticed Abort Scan and stopped."""
        self.checking = False
        self._reset()
        self.app._set_busy(False, "Check aborted. Nothing was changed.", ok=None)
        self.orb.abort()

    def _reset(self):
        """Back to 'not checked': an aborted check's results are dropped."""
        self._steps = {}
        self.checked = False
        self.outdated, self.current, self.note = [], [], ""
        self.ticked.clear()
        self.hidden.clear()
        self.app.set_nav_badge(self, None)
        self.refresh()

    def _check_done(self, out, cur, note, err):
        self.checking = False
        self.checked = True
        self.last_check = time.time()
        for r in out + cur:
            r["key"] = f"{r.get('id') or ''}|{r['name']}"           # unique (several pip rows share an id)
            r.setdefault("publisher", "")
            r.setdefault("icon_ref", "")
        self.outdated, self.current, self.note = out, cur, note
        self.panel.list.shut.add("untracked")                # long: folded until opened
        self.hidden.clear()
        self.ticked = {r["key"] for r in out if r["selectable"] and not self._set_aside(r)}
        n_up, n_eol = self._counts()                                   # skipped versions don't count
        self.app.dash_record("pkg:" + self.label, updates=n_up, items=len(out) + len(cur), err=bool(err))
        n_att = n_up + n_eol                                           # same count as the header
        self._badge(bool(err))
        if err:
            msg = f"{self.label}: check failed - see log."
            messagebox.showerror(self.label, "Couldn't check for updates:\n\n" + err[:400], parent=self.app)
        else:
            msg = (f"{self.label}: {n_up} update(s) available." if n_up else
                   f"{self.label}: {n_eol} version(s) past end of support - see Download." if n_eol
                   else f"{self.label}: nothing to update.")
            self.app.log(msg)
        self.app._set_busy(False, msg, ok=not err)
        self.refresh()
        self.orb.finish(n_att, bool(err))                 # the result pops up, then the page shows
        todo = [(r["key"], r["icon_ref"]) for r in out + cur if r["icon_ref"] and r["key"] not in self.icons]
        if todo:
            threading.Thread(target=self._icon_worker, args=(todo,), daemon=True).start()

    def _icon_worker(self, todo):
        for key, ref in todo:
            try:
                p = parse_icon_ref(ref)
                rgba = extract_icon_rgba(p[0], p[1], self.icon_px) if p else None
            except Exception:
                rgba = None
            if rgba:
                self.app.ui(lambda key=key, rgba=rgba: self._got_icon(key, rgba))

    def _got_icon(self, key, rgba):
        self.icons[key] = rgba
        if self._icon_job is None:
            self._icon_job = self.after(160, self._icons_paint)

    def _icons_paint(self):
        self._icon_job = None
        self.list.redraw()

    # ---- update (same winget flow as before) ------------------------------------------------
    def update_now(self):
        self.start_update([r for r in self._selectable() if r["key"] in self.ticked])

    def start_update(self, chosen):
        app = self.app
        chosen = [r for r in chosen if r["selectable"] and (r["id"] or r.get("cmd"))]
        if app.busy or not chosen:
            return
        names = "\n".join(f"  - {r['name']}  ({r['installed']} → {r['latest']})" for r in chosen[:15])
        if len(chosen) > 15:
            names += f"\n  ...and {len(chosen) - 15} more"
        n_pip = sum(1 for r in chosen if r.get("cmd") and r["cmd"][0] != "winget")
        how = "with winget" if not n_pip else "with pip" if n_pip == len(chosen) else "with winget and pip"
        pip_note = "pip rows run 'python -m pip install --upgrade pip' for that Python.\n\n" if n_pip else ""
        noun = "program" if self.label == "Programs" else "item"
        if not messagebox.askyesno(
                "Confirm update",
                f"Update {len(chosen)} {noun}{'s' if len(chosen) != 1 else ''} {how}?\n\n{names}\n\n{pip_note}"
                "Installers run silently and may ask for approval. Some programs must be closed "
                "first, and a restart can be needed afterwards.", parent=app):
            return
        app._set_busy(True, "Updating... do not shut down the PC.")
        app.run_task(self._update_worker, (chosen,), critical=True)

    def _update_worker(self, items):
        app = self.app
        # winget updates first and pip last: a Python update can bring back its bundled pip.
        items = sorted(items, key=lambda r: bool(r.get("cmd")))
        if any(not r.get("cmd") for r in items) and not winget_available():
            app.log("ERROR: winget was not found. Install 'App Installer' from the Microsoft Store.")
            app.ui(lambda: app._set_busy(False, "winget not found.", ok=False))
            return
        ok = failed = 0
        total = len(items)
        for i, r in enumerate(items):
            app.progress_to(i / total, (i + 0.9) / total, 0.5)
            app.log(f"Updating {r['name']} ({r['id']})...")
            own_cmd = bool(r.get("cmd"))
            try:
                rc = u32(stream_command(r["cmd"], app.log) if own_cmd else run_winget_upgrade(r["id"], app.log))
            except Exception as e:
                rc = None
                app.log(f"ERROR: {e}")
            if rc in ((0,) if own_cmd else (0, WINGET_NO_UPGRADE)):
                ok += 1
                app.log(f"[OK]     {r['name']}")
                add_history(f"Updated {r['name']}" + (f" to {r['latest']}" if r.get("latest") not in (None, "", "-") else ""),
                            f"from {r['installed']}" if r.get("installed") not in (None, "", "-") else "", "update")
            else:
                failed += 1
                code = f"{rc:#010x}" if rc is not None else "error"
                app.log(f"[FAILED] {r['name']} ({'exit' if own_cmd else 'winget'} code {code}).")
        app.log(f"Done: {ok} succeeded, {failed} failed.")
        app.ui(lambda: self._update_done(ok, failed))

    def _update_done(self, ok, failed):
        self.app._set_busy(False, f"Finished: {ok} updated, {failed} failed.", ok=(failed == 0))
        messagebox.showinfo("Update finished", f"{ok} updated, {failed} failed.\n\n"
                            "A restart may be needed for some changes.", parent=self.app)
        self.start_check()


STARTUP_GROUPS = (
    ("risk", "Needs a look", "Its file or signature couldn't be confirmed. Keep it off unless you recognise it."),
    ("on", "Starts at sign-in", "These run the moment you sign in."),
    ("late", "Delayed", "These start a little after you sign in, so they don't slow it down."),
    ("off", "Off", "These don't start with Windows."),
)
STARTUP_FILTERS = (("all", "All"), ("on", "On"), ("off", "Off"), ("late", "Delayed"),
                   ("risk", "Needs a look"), ("high", "High impact"))
STARTUP_GO = ("#ff6f5e", "#ffa45f")                    # the orange of the app's main buttons


def fade_line(cv, x0, x1, y, col, bg, n=14, edge=0.22):
    """A 1 px line that fades in from bg at its left end and out again at its right end."""
    for k in range(n):
        t0, t1 = k / n, (k + 1) / n
        mid = (t0 + t1) / 2
        a = max(0.0, min(1.0, mid / edge, (1 - mid) / edge))
        cv.create_line(x0 + (x1 - x0) * t0, y, x0 + (x1 - x0) * t1, y, fill=blend(bg, col, a), width=1)


def draw_switch(cv, x0, cy, w, h, pos, c, bg, late=False, dim=False):
    """An on/off switch whose left edge is at x0: a true pill (a thick line with round ends,
    so its ends are half circles) and a knob with a soft shadow. pos: 0 off .. 1 on, in
    between while it slides; the colour fades with it. Drawn anti-aliased when the canvas
    is inside an AALayer that exposes its painter (_aa_p), else with plain canvas shapes."""
    r = h / 2
    pos = max(0.0, min(1.0, pos))
    on_col = blend(c["accent"], "#c084fc", 0.45) if late else c["accent"]
    off_fill, off_edge = blend(bg, c["muted"], 0.20), blend(bg, c["muted"], 0.42)
    fill = blend(off_fill, on_col, pos)
    edge = blend(off_edge, on_col, pos)
    if dim:
        fill, edge = blend(bg, fill, 0.5), blend(bg, edge, 0.5)
    k = r - max(2.0, h * 0.13)                          # the knob's radius
    kx = x0 + r + (w - 2 * r) * pos
    knob = "#ffffff" if not dim else blend(bg, "#ffffff", 0.7)
    p = getattr(cv, "_aa_p", None)
    if p is not None:
        p.line((x0 + r, cy, x0 + w - r, cy), edge, h, cap="round")                  # the rim
        p.line((x0 + r, cy, x0 + w - r, cy), fill, h - max(1.0, h * 0.09), cap="round")
        sh = max(1.0, h * 0.06)                                                     # the knob's shadow
        p.oval(kx - k, cy - k + sh, kx + k, cy + k + sh, fill="#000000", alpha=0.18 * (1 - 0.5 * pos) + 0.1)
        p.oval(kx - k, cy - k, kx + k, cy + k, fill=knob)
    else:
        cv.create_line(x0 + r, cy, x0 + w - r, cy, fill=edge, width=h, capstyle="round")
        cv.create_line(x0 + r, cy, x0 + w - r, cy, fill=fill, width=max(1, h - 2), capstyle="round")
        cv.create_oval(kx - k, cy - k, kx + k, cy + k, fill=knob, outline="")


class StartupSummary(tk.Canvas):
    """Top of the Startup Apps page: a meter of how much starts at sign-in (the processor
    seconds Windows measured then, or else how many apps start then) and a short verdict.
    The meter's arc runs green to amber to red, ends in a glowing knob, and a soft shine
    travels along it; a new value springs into place and the number counts with it. While
    changes wait to be applied, the part they take off (or add) pulses."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, height=tab.app.px(128))
        self.tab, self.px = tab, tab.app.px
        self._aa_p = None
        self.val = Spring(k=110, z=0.55)                 # the meter's reading (a little bouncy)
        self._job, self._last, self.t0 = None, time.perf_counter(), time.perf_counter()
        self.f_head = tkfont.Font(root=self, family=HEAD, size=15, weight="bold")
        self.f_num = tkfont.Font(root=self, family=HEAD, size=22, weight="bold")
        self.f_txt = tkfont.Font(root=self, family=FONT, size=10)
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Map>", lambda _e: self._kick(), add="+")

    def update_values(self):
        """New figures: the meter springs there (or jumps, with animations off)."""
        target = self.tab.sign_in_load(True)[0] if self.tab.scanned else 0.0
        if windows_animations_on():
            self.val.target = target
        else:
            self.val.snap(target)
        self.redraw()
        self._kick()

    def _kick(self):
        if self._job is None:
            self._last = time.perf_counter()
            self._job = self.after(16, self._tick)

    def _tick(self):
        """About 30 frames a second while the page shows (the shine keeps moving); slow
        polling while it is hidden; nothing at all with animations off."""
        self._job = None
        if not windows_animations_on():
            self.val.snap(self.val.target)
            self.redraw()
            return
        now = time.perf_counter()
        dt, self._last = min(0.05, now - self._last), now
        try:
            shown = self.winfo_viewable()
        except tk.TclError:
            return
        if shown:
            self.val.step(dt)
            self.redraw()
        self._job = self.after(33 if shown else 500, self._tick)

    @staticmethod
    def level(value, unit):
        lo, hi = (2.0, 4.0) if unit == "s" else (5, 9)
        return "heavy" if value >= hi else "medium" if value >= lo else "light"

    @staticmethod
    def _ramp(c, f):
        """The meter's colour at f (0..1) of its 'heavy' mark: green, then amber, then red."""
        f = max(0.0, min(1.0, f))
        return blend(c["good"], c["warn"], f * 2) if f < 0.5 else blend(c["warn"], c["bad"], (f - 0.5) * 2)

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        p = self._aa_p
        if not c or p is None:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        bg, surf = c["bg"], c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 100:
            return
        round_rect(self, px(1), px(1), W - px(2), H - px(2), px(18), fill=surf, outline=c["border"])
        anim = windows_animations_on()
        t = time.perf_counter() - self.t0 if anim else 0.0
        R, wd = px(42), px(9)
        gx, gy = px(30) + R + wd, H / 2 + px(5)
        box = (gx - R, gy - R, gx + R, gy + R)
        A0, SWEEP = 225.0, 270.0                           # open at the bottom, filling clockwise
        p.arc(*box, A0, -SWEEP, blend(surf, c["muted"], 0.13), wd)
        tx = gx + R + wd + px(32)
        tw = W - tx - px(24)
        if not tab.scanned:
            self.create_text(gx, gy - px(3), text="–", font=self.f_num, fill=c["muted"])
            self.create_text(tx, H / 2 - px(12), text="Not scanned yet", anchor="w", font=self.f_head,
                             fill=c["text"])
            self.create_text(tx, H / 2 + px(14), anchor="w", font=self.f_txt, fill=c["muted"],
                             text="Scan to see what starts when you sign in.")
            return
        now_v, unit, measured = tab.sign_in_load(False)
        next_v = tab.sign_in_load(True)[0]
        heavy = 4.0 if unit == "s" else 9.0
        top = float(max(8 if unit == "s" else 12, math.ceil(max(now_v, next_v))))
        v = max(0.0, self.val.x)
        frac = min(1.0, v / top)

        def ang(f):
            return A0 - SWEEP * f
        # what Apply takes off (green) or adds (amber), pulsing
        lo, hi = sorted((now_v, next_v))
        if hi - lo > 0.01:
            pulse = 0.5 + 0.5 * math.sin(t * 4)
            col = c["good"] if next_v < now_v else c["warn"]
            p.arc(*box, ang(lo / top), -SWEEP * (hi - lo) / top, blend(surf, col, 0.22 + 0.22 * pulse), wd,
                  cap="butt")
        # the filled arc, in short steps of its colour ramp
        if frac > 0.002:
            n = max(2, int(frac * 54))
            step = frac / n
            for k in range(n):
                f0 = k * step
                col = self._ramp(c, (f0 + step / 2) * top / heavy)
                p.arc(*box, ang(f0) + (0.6 if k else 0), -(SWEEP * step + (0.6 if k else 0)), col, wd,
                      cap="round" if k == 0 else "butt")
            if anim and frac > 0.05:                       # the shine travelling along it
                pos = (t % 2.6) / 2.6 * (frac + 0.12) - 0.06
                for k in range(8):
                    f = pos + (k - 4) * 0.012
                    if 0 <= f <= frac - 0.006:
                        glow = 1 - abs(k - 3.5) / 4.0
                        base = self._ramp(c, f * top / heavy)
                        p.arc(*box, ang(f), -SWEEP * 0.0125, blend(base, "#ffffff", 0.5 * glow), wd * 0.62,
                              cap="butt")
            # the knob at the end, with a soft glow round it
            end = self._ramp(c, frac * top / heavy)
            a = math.radians(ang(frac))
            kx, ky = gx + R * math.cos(a), gy - R * math.sin(a)
            breathe = 0.5 + 0.5 * math.sin(t * 2.4)
            for f, al in ((2.3, 0.10), (1.6, 0.18)):
                g = wd * 0.5 * f * (1 + 0.12 * breathe)
                p.oval(kx - g, ky - g, kx + g, ky + g, fill=end, alpha=al)
            kr = wd * 0.62
            p.oval(kx - kr, ky - kr, kx + kr, ky + kr, fill="#ffffff", outline=end, width=max(1.0, px(2)))
        num = f"{v:.1f}" if unit == "s" else f"{max(0, int(round(v)))}"
        self.create_text(gx, gy - px(5), text=num, font=self.f_num, fill=c["text"])
        self.create_text(gx, gy + px(17), text="SECONDS" if unit == "s" else "APPS", font=(FONT, 7, "bold"),
                         fill=c["muted"])
        # the verdict, one line under it, and what Apply would change
        lvl = self.level(now_v, unit)
        head = "Your sign-in load is "
        y = H / 2 - px(20)
        self.create_text(tx, y, text=head, anchor="w", font=self.f_head, fill=c["text"])
        self.create_text(tx + self.f_head.measure(head), y, text=lvl, anchor="w", font=self.f_head,
                         fill={"light": c["good"], "medium": c["warn"], "heavy": c["bad"]}[lvl])
        n = len(tab.starters(False))
        line = f"{n} app{'s' if n != 1 else ''} start when you sign in"
        if measured:
            line += f" · {now_v:.1f} s of processor time"
        elif tab.impact_info == "admin":
            line += " · run as administrator to measure their time"
        y += px(26)
        self.create_text(tx, y, text=UninstallList._fit(self, line, tw, self.f_txt), anchor="w", font=self.f_txt,
                         fill=c["muted"])
        if abs(next_v - now_v) > 0.01:
            d = next_v - now_v
            amount = f"{abs(d):.1f} s" if unit == "s" else f"{int(abs(d))} app{'s' if abs(d) != 1 else ''}"
            after = f"{next_v:.1f} s" if unit == "s" else f"{int(next_v)} app{'s' if int(next_v) != 1 else ''}"
            self.create_text(tx, y + px(24), anchor="w", font=(FONT, 10, "bold"),
                             fill=c["good"] if d < 0 else c["warn"],
                             text=f"After Apply: {after}  ({'−' if d < 0 else '+'}{amount})")


class StartupFilters(tk.Canvas):
    """The filter pills above the list: All, On, Off, Delayed, Needs a look, High impact."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, height=tab.app.px(34))
        self.tab, self.px = tab, tab.app.px
        self.hover, self._hits = None, []
        self.font = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def _at(self, x):
        return next((k for k, x0, x1 in self._hits if x0 <= x <= x1), None)

    def _set_hover(self, k):
        if k != self.hover:
            self.hover = k
            self.configure(cursor="hand2" if k else "")
            self.redraw()

    def _motion(self, e):
        self._set_hover(self._at(e.x))

    def _click(self, e):
        k = self._at(e.x)
        if k and self.tab.enabled:
            self.tab.set_filter(k)

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        bg = c["bg"]
        self.configure(bg=bg)
        H = self.winfo_height()
        x, h, self._hits = px(1), px(28), []
        y0 = (H - h) / 2
        measured = any(e.get("impact") for e in tab.entries.values())
        for k, label in STARTUP_FILTERS:
            n = tab.filter_count(k)
            if k != tab.filter and ((k in ("late", "risk") and not n) or (k == "high" and not measured)):
                continue                                 # nothing to show: no pill
            count = str(n) if tab.scanned else ""
            w = self.font.measure(label) + (self.font.measure(count) + px(6) if count else 0) + px(24)
            on = tab.filter == k
            alert = k == "risk" and n > 0
            if on:
                round_rect(self, x, y0, x + w, y0 + h, h / 2, fill=c["accent"], outline="")
            else:
                round_rect(self, x, y0, x + w, y0 + h, h / 2, fill=c["surface"],
                           outline=c["accent"] if self.hover == k else c["border"], width=max(1, px(1.3)))
            fg = "#ffffff" if on else (c["bad"] if alert else c["text"])
            self.create_text(x + px(12), y0 + h / 2, text=label, anchor="w", font=self.font, fill=fg)
            if count:
                self.create_text(x + w - px(12), y0 + h / 2, text=count, anchor="e", font=self.font,
                                 fill=blend(c["accent"], "#ffffff", 0.75) if on else c["muted"])
            self._hits.append((k, x, x + w))
            x += w + px(6)


class StartupList(DragScrollbar, tk.Canvas):
    """The startup apps, in one panel per group (needs a look, at sign-in, delayed, off), with
    rows split by lines that fade out at both ends. Each row: the app's icon, name, signature
    and delay chips, publisher and where it starts from, its measured impact, and a switch.
    Pointing at a row shows Delay and Open location; clicking it opens its details."""

    ROW, HEAD = "app", "head"

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self.offset, self.hover = 0, None
        self.rows, self.boxes, self.total_h, self._hits = [], {}, 0, []
        self._aa_p = None
        self._imgs = {}
        self._sw, self._sw_job, self._sw_last = {}, None, 0.0     # app id -> Spring of its switch
        self.f_name = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=9)
        self.f_chip = tkfont.Font(root=self, family=FONT, size=8, weight="bold")
        self._sb_init()
        self.bind("<Configure>", lambda _e: self.rebuild())
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    # ---- model -> rows ---------------------------------------------------------------
    def rebuild(self):
        px, tab = self.px, self.tab
        vis = tab.visible()
        rows, boxes, y = [], {}, px(4)
        for key, title, hint in STARTUP_GROUPS:
            items = sorted((e for e in vis if tab.group_of(e) == key),
                           key=lambda e: (-tab._impact_score(e), e["name"].lower()))
            if not items:
                continue
            rows.append({"t": self.HEAD, "key": key, "title": title, "hint": hint, "count": len(items),
                         "y": y, "h": px(26)})
            y += px(30)
            start = y
            for e in items:
                rows.append({"t": self.ROW, "e": e, "y": y + px(3), "h": px(46), "box": key})
                y += px(46)
            boxes[key] = (start, y + px(6))
            y += px(6) + px(18)
        self.rows, self.boxes = rows, boxes
        self.total_h = y + px(64)                     # room for the pending-changes bar
        self.offset = max(0, min(self.offset, self.total_h - self.winfo_height()))
        self.redraw()

    def _switch_pos(self, iid, on):
        """Where this app's switch knob is (0 off .. 1 on): it slides to a new state."""
        sp = self._sw.get(iid)
        target = 1.0 if on else 0.0
        if sp is None:
            sp = self._sw[iid] = Spring(x=target, k=380, z=0.68)
        elif sp.target != target:
            sp.target = target
            if windows_animations_on():
                self._sw_kick()
            else:
                sp.snap(target)
        return sp.x

    def _sw_kick(self):
        if self._sw_job is None:
            self._sw_last = time.perf_counter()
            self._sw_job = self.after(16, self._sw_tick)

    def _sw_tick(self):
        self._sw_job = None
        now = time.perf_counter()
        dt, self._sw_last = min(0.05, now - self._sw_last), now
        moving = False
        for sp in self._sw.values():
            moving = sp.step(dt) or moving
        self.redraw()
        if moving:
            self._sw_job = self.after(16, self._sw_tick)

    def _content_h(self):
        return self.total_h

    # ---- input ---------------------------------------------------------------------------
    def _wheel(self, e):
        H = self.winfo_height()
        self.offset = max(0, min(max(0, self.total_h - H), self.offset - (e.delta / 120) * self.px(46) * 2))
        self._motion(e)
        self.redraw()

    def _row_at(self, y):
        y += self.offset
        for i, r in enumerate(self.rows):
            if r["t"] == self.ROW and r["y"] <= y < r["y"] + r["h"]:
                return i
        return None

    def _hit(self, x, y):
        return next((k for k, i, x0, y0, x1, y1 in self._hits if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None else "")
            self.redraw()

    def _motion(self, e):
        if self._sb_drag is not None:
            return
        self._set_hover(None if self._sb_set_hover(e.x) else self._row_at(e.y))

    def _click(self, e):
        if self._sb_press(e):
            return
        i = self._row_at(e.y)
        if i is None or not self.tab.enabled:
            return
        ent = self.rows[i]["e"]
        what = self._hit(e.x, e.y)
        if what == "switch":
            self.tab.toggle(ent["id"])
        elif what == "delay":
            self.tab.delay_menu(ent, e.x_root, e.y_root)
        elif what == "open":
            self.tab.open_location(ent)
        else:
            self.tab.show_details(ent)

    # ---- drawing -------------------------------------------------------------------------
    def _icon(self, e, x, cy, s, bg):
        rgba = self.tab.icons.get(e["id"])
        if rgba:
            key = (e["id"], bg)
            img = self._imgs.get(key)
            if img is None:
                img = self._imgs[key] = rgba_to_photo(self, rgba, self.tab.icon_px, bg)
            self.create_image(x, cy, image=img, anchor="w")
            return
        col = _TILE_COLOURS[sum(map(ord, e["name"])) % len(_TILE_COLOURS)]
        round_rect(self, x, cy - s / 2, x + s, cy + s / 2, s * 0.26, fill=col, outline="")
        first = next((ch for ch in e["name"] if ch.isalnum()), "?")
        self.create_text(x + s / 2, cy, text=first.upper(), fill="#ffffff", font=(HEAD, 10, "bold"))

    def _chip(self, x, cy, text, fg, fill):
        w = self.f_chip.measure(text) + self.px(12)
        h = self.px(16)
        round_rect(self, x, cy - h / 2, x + w, cy + h / 2, h / 2, fill=fill, outline="")
        self.create_text(x + w / 2, cy, text=text, font=self.f_chip, fill=fg)
        return x + w + self.px(5)

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        bg, surf = c["bg"], c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        self._hits = []
        if W < 120:
            return
        if not self.rows:
            msg = ("Reading startup apps and checking their signatures…" if tab.scanning else
                   "No startup apps match. Clear the search or pick another filter." if tab.entries else
                   "No startup apps found." if tab.scanned else
                   "Press Scan startup apps to see what runs when you sign in.")
            self.create_text(W / 2, px(70), text=msg, fill=c["muted"], font=(FONT, 10), width=W - px(60),
                             justify="center")
            return
        off = self.offset
        bx0, bx1 = px(2), W - px(14)
        line = c["border"]
        for key, (y0, y1) in self.boxes.items():
            if y1 - off < 0 or y0 - off > H:
                continue
            edge = blend(c["border"], c["bad"], 0.5) if key == "risk" else c["border"]
            round_rect(self, bx0, y0 - off, bx1, y1 - off, px(14), fill=surf, outline=edge)
        narrow = W < px(700)
        sw_w, sw_h = px(38), px(21)
        acts_w = px(112)
        any_impact = any(e.get("impact") for e in tab.entries.values())
        imp_w = (px(54) + (0 if narrow else px(72)) + px(44)) if any_impact else 0
        prev = None
        for i, r in enumerate(self.rows):
            y0 = r["y"] - off
            if y0 > H or y0 + r["h"] < 0:
                prev = r
                continue
            cy = y0 + r["h"] / 2
            if r["t"] == self.HEAD:
                t = self.create_text(bx0 + px(4), cy, text=r["title"].upper(), anchor="w", font=(FONT, 8, "bold"),
                                     fill=c["bad"] if r["key"] == "risk" else c["muted"])
                bb = self.bbox(t)
                x = (bb[2] if bb else bx0 + px(80)) + px(8)
                cw = self.f_chip.measure(str(r["count"])) + px(12)
                round_rect(self, x, cy - px(8), x + cw, cy + px(8), px(8), fill=blend(bg, c["muted"], 0.16), outline="")
                self.create_text(x + cw / 2, cy, text=str(r["count"]), font=self.f_chip, fill=c["text"])
                if r["key"] == "risk" and not narrow:     # only the group that needs explaining
                    self.create_text(x + cw + px(10), cy, text=r["hint"], anchor="w", font=(FONT, 9), fill=c["muted"])
                prev = r
                continue
            e = r["e"]
            hov = i == self.hover
            wanted = tab._wanted(e)
            changed = e["id"] in tab.pending
            risk = e["verify_kind"] == "bad"
            row_bg = surf
            if hov:
                row_bg = blend(surf, c["text"], 0.05)
            elif risk:
                row_bg = blend(surf, c["bad"], 0.07)
            if row_bg != surf:
                round_rect(self, bx0 + px(4), y0 + px(1), bx1 - px(4), y0 + r["h"] - px(1), px(10), fill=row_bg, outline="")
            if prev is not None and prev.get("box") == r["box"] and not hov and self.hover != i - 1:
                span = bx1 - bx0
                fade_line(self, bx0 + span * 0.06, bx1 - span * 0.06, y0, line, surf)
            prev = r
            if changed:
                round_rect(self, bx0 + px(6), cy - px(11), bx0 + px(9), cy + px(11), px(1.5), fill=c["accent"], outline="")
            ix = bx0 + px(16)
            self._icon(e, ix, cy, px(28), row_bg)
            # right side, from the edge in: switch, actions (on hover), impact
            sx0 = bx1 - px(16) - sw_w
            draw_switch(self, sx0, cy, sw_w, sw_h, self._switch_pos(e["id"], wanted), c, row_bg,
                        late=bool(wanted and e.get("delay")),
                        dim=not tab.enabled)
            self._hits.append(("switch", i, sx0 - px(6), y0, sx0 + sw_w + px(6), y0 + r["h"]))
            ax1 = sx0 - px(12)
            if hov and tab.enabled:
                bh = px(26)
                fx0 = ax1 - px(30)
                round_rect(self, fx0, cy - bh / 2, ax1, cy + bh / 2, px(8), fill=blend(row_bg, c["muted"], 0.16), outline="")
                draw_item_icon(self, "folder", (fx0 + ax1) / 2, cy, px(15), px)
                self._hits.append(("open", i, fx0, cy - bh / 2, ax1, cy + bh / 2))
                label = "Delay…"
                dw = self.f_chip.measure(label) + px(20)
                dx1 = fx0 - px(5)
                dx0 = dx1 - dw
                round_rect(self, dx0, cy - bh / 2, dx1, cy + bh / 2, px(8), fill=blend(row_bg, c["accent"], 0.16), outline="")
                self.create_text((dx0 + dx1) / 2, cy, text=label, font=self.f_chip, fill=c["accent"])
                self._hits.append(("delay", i, dx0, cy - bh / 2, dx1, cy + bh / 2))
            imx1 = ax1 - acts_w + px(4)
            imx0 = imx1 - imp_w
            m = e.get("impact")
            if m:
                lvl = impact_level(m)
                col = {"High": c["bad"], "Medium": c["warn"], "Low": c["good"]}[lvl]
                pw = px(54)
                round_rect(self, imx0, cy - px(9), imx0 + pw, cy + px(9), px(9), fill=blend(row_bg, col, 0.16), outline="")
                self.create_text(imx0 + pw / 2, cy, text=lvl, font=self.f_chip, fill=col)
                if not narrow:
                    bx = imx0 + pw + px(8)
                    bw = px(60)
                    round_rect(self, bx, cy - px(2.5), bx + bw, cy + px(2.5), px(2.5), fill=blend(row_bg, c["muted"], 0.18), outline="")
                    fw = max(px(5), bw * min(1.0, m["cpu"] / 2.0))
                    round_rect(self, bx, cy - px(2.5), bx + fw, cy + px(2.5), px(2.5), fill=col, outline="")
                self.create_text(imx1, cy, text=f"{m['cpu']:.1f} s", anchor="e", font=(FONT, 9), fill=c["muted"])
            elif any_impact:
                self.create_text(imx1, cy, text="–", anchor="e", font=(FONT, 9), fill=blend(row_bg, c["muted"], 0.7))
            # name, chips (only what's out of the ordinary), publisher and source
            tx = ix + px(40)
            room = imx0 - px(14) - tx
            name_col = c["text"] if wanted else blend(row_bg, c["text"], 0.55)
            name = UninstallList._fit(self, e["name"], max(px(60), room * 0.62), self.f_name)
            t = self.create_text(tx, cy - px(8), text=name, anchor="w", font=self.f_name, fill=name_col)
            bb = self.bbox(t)
            x = (bb[2] if bb else tx + px(100)) + px(8)
            kind = e["verify_kind"]
            chips = ([] if kind == "good" else                     # signed: the usual case, no chip
                     [(e["verified"], c["bad"], blend(row_bg, c["bad"], 0.14))] if kind == "bad" else
                     [(e["verified"], c["muted"], blend(row_bg, c["muted"], 0.14))])
            if wanted and e.get("delay"):
                chips.append((f"+{fmt_delay(e['delay'])}", c["accent"], blend(row_bg, c["accent"], 0.15)))
            if changed:
                chips.append(("Will start" if tab.pending[e["id"]] else "Will be off", "#ffffff", c["accent"]))
            for text, fg, fill in chips:
                if x + self.f_chip.measure(text) + px(12) > tx + room:
                    break
                x = self._chip(x, cy - px(8), text, fg, fill)
            sub = " · ".join(s for s in (e["publisher"] or "Unknown publisher", e["source"]) if s)
            self.create_text(tx, cy + px(10), text=UninstallList._fit(self, sub, room, self.f_sub), anchor="w",
                             font=self.f_sub, fill=c["muted"])
        self._sb_draw(c, W, H)


class StartupPendingBar(tk.Canvas):
    """The bar that rises at the bottom of the list while changes wait to be applied:
    how many, what they do to the sign-in load, Undo and Apply."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, height=tab.app.px(52))
        self.tab, self.px = tab, tab.app.px
        self._hits, self.hover, self.shown = [], None, False
        self.f_b = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_go = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def _at(self, x, y):
        return next((k for k, x0, y0, x1, y1 in self._hits if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hover(self, k):
        if k != self.hover:
            self.hover = k
            self.configure(cursor="hand2" if k else "")
            self.redraw()

    def _motion(self, e):
        self._set_hover(self._at(e.x, e.y))

    def _click(self, e):
        k = self._at(e.x, e.y)
        if k == "apply":
            self.tab.start_apply()
        elif k == "undo":
            self.tab.undo_changes()

    def text(self):
        tab = self.tab
        n = len(tab.pending)
        now_v, unit, _m = tab.sign_in_load(False)
        d = now_v - tab.sign_in_load(True)[0]
        what = f"{n} change{'s' if n != 1 else ''}"
        if abs(d) < 0.01 or tab.details.shown:         # (beside the details panel: short)
            return what, ""
        if unit == "s":
            return what, f"sign-in {abs(d):.1f} s {'faster' if d > 0 else 'slower'}"
        k = int(abs(d))
        return what, f"{k} app{'s' if k != 1 else ''} {'fewer' if d > 0 else 'more'} at sign-in"

    def sync(self):
        """Show or hide it (it rises and drops) and redraw it."""
        want = bool(self.tab.pending) and self.tab.scanned
        if want:
            what, gain = self.text()
            w = (self.f_b.measure(what) + (self.f_b.measure("  ·  " + gain) if gain else 0)
                 + self.f_b.measure("Undo") + self.f_go.measure("Apply changes") + self.px(122))
            self.configure(width=w)
            beside = self.tab.details.winfo_reqwidth() / 2 if self.tab.details.shown else 0
            self.place(relx=0.5, rely=1.0, anchor="s", x=-beside, y=-self.px(14))
            if not self.shown:
                self.shown = True
                tk.Misc.tkraise(self)          # (a canvas's own lift() raises items)
        elif self.shown:
            self.shown = False
            self.place_forget()
        self.redraw()

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c or not self.shown:
            return
        px = self.px
        self.delete("all")
        bg = c["bg"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 50:
            return
        dark = c["text"]                                   # the bar is the theme's ink colour
        round_rect(self, px(1), px(4), W - px(1), H - px(2), (H - px(6)) / 2, fill=dark, outline="")
        what, gain = self.text()
        x = px(22)
        t = self.create_text(x, H / 2 + px(1), text=what, anchor="w", font=self.f_b, fill=bg)
        bb = self.bbox(t)
        x = bb[2] if bb else x + px(80)
        if gain:
            t = self.create_text(x, H / 2 + px(1), text="  ·  " + gain, anchor="w", font=self.f_b,
                                 fill=blend(dark, bg, 0.7))
            bb = self.bbox(t)
            x = bb[2] if bb else x + px(120)
        gw = self.f_go.measure("Apply changes") + px(36)
        gx1, gy0, gy1 = W - px(7), px(10), H - px(8)
        gx0 = gx1 - gw
        go = blend(STARTUP_GO[0], STARTUP_GO[1], 0.5)
        round_rect(self, gx0, gy0, gx1, gy1, (gy1 - gy0) / 2,
                   fill=blend(go, "#ffffff", 0.12) if self.hover == "apply" else go, outline="")
        self.create_text((gx0 + gx1) / 2, (gy0 + gy1) / 2, text="Apply changes", font=self.f_go, fill="#ffffff")
        ux1 = gx0 - px(10)
        ux0 = ux1 - self.f_b.measure("Undo") - px(16)
        self.create_text((ux0 + ux1) / 2, H / 2 + px(1), text="Undo", font=self.f_b,
                         fill=bg if self.hover == "undo" else blend(dark, bg, 0.75))
        self._hits = [("apply", gx0, gy0, gx1, gy1), ("undo", ux0, gy0, ux1, gy1)]


class StartupDetails(tk.Canvas):
    """The panel that slides in over the list's right side for one app: what it costs at
    sign-in, how it is signed, where it starts from, and buttons to switch, delay or find it."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, width=tab.app.px(340))
        self.tab, self.px = tab, tab.app.px
        self.e, self.shown, self._hits, self.hover = None, False, [], None
        self._img = None
        self.f_title = tkfont.Font(root=self, family=HEAD, size=13, weight="bold")
        self.f_b = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def _at(self, x, y):
        return next((k for k, x0, y0, x1, y1 in self._hits if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hover(self, k):
        if k != self.hover:
            self.hover = k
            self.configure(cursor="hand2" if k else "")
            self.redraw()

    def _motion(self, e):
        self._set_hover(self._at(e.x, e.y))

    def _click(self, e):
        k, ent = self._at(e.x, e.y), self.e
        if k == "close" or ent is None:
            self.hide()
        elif not self.tab.enabled:
            return
        elif k == "toggle":
            self.tab.toggle(ent["id"])
        elif k == "delay":
            self.tab.delay_menu(ent, e.x_root, e.y_root)
        elif k == "open":
            self.tab.open_location(ent)

    def show(self, e):
        self.e = e
        if not self.shown:
            self.shown = True
            self.place(relx=1.0, rely=0.0, relheight=1.0, anchor="ne")
            tk.Misc.tkraise(self)          # (a canvas's own lift() raises items)
            self.tab.pending_bar.sync()       # it moves over to make room
        self.redraw()

    def hide(self):
        if self.shown:
            self.shown, self.e = False, None
            self.place_forget()
            self.tab.pending_bar.sync()

    def refresh(self):
        """The app shown may have changed (a rescan): show its new state, or close."""
        if self.shown and self.e is not None:
            e = self.tab.entries.get(self.e["id"])
            if e is None:
                self.hide()
            else:
                self.e = e
                self.redraw()

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        e = self.e
        if not c or not self.shown or e is None:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        bg, surf = c["bg"], c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 100:
            return
        round_rect(self, px(8), px(2), W - px(2), H - px(2), px(16), fill=surf, outline=c["border"])
        x0, x1 = px(28), W - px(22)
        self._hits = []
        # head: icon, name, publisher, close
        rgba = tab.icons.get(e["id"])
        if rgba:
            self._img = rgba_to_photo(self, rgba, tab.icon_px, surf)
            self.create_image(x0, px(44), image=self._img, anchor="w")
        else:
            col = _TILE_COLOURS[sum(map(ord, e["name"])) % len(_TILE_COLOURS)]
            round_rect(self, x0, px(30), x0 + px(28), px(58), px(7), fill=col, outline="")
            self.create_text(x0 + px(14), px(44), text=e["name"][:1].upper(), fill="#ffffff", font=(HEAD, 10, "bold"))
        tx = x0 + px(40)
        self.create_text(tx, px(36), text=UninstallList._fit(self, e["name"], x1 - tx - px(36), self.f_title),
                         anchor="w", font=self.f_title, fill=c["text"])
        self.create_text(tx, px(57), text=e["publisher"] or "Unknown publisher", anchor="w", font=(FONT, 9),
                         fill=c["muted"])
        cr = px(14)
        ccx, ccy = x1 - cr, px(34)
        self.create_oval(ccx - cr, ccy - cr, ccx + cr, ccy + cr, outline="",
                         fill=blend(surf, c["muted"], 0.25 if self.hover == "close" else 0.13))
        k = px(4.5)
        for s in (1, -1):
            self.create_line(ccx - k, ccy - k * s, ccx + k, ccy + k * s, fill=c["text"], width=max(1, px(1.6)),
                             capstyle="round")
        self._hits.append(("close", ccx - cr, ccy - cr, ccx + cr, ccy + cr))
        # why it matters
        m = e.get("impact")
        if e["verify_kind"] == "bad":
            why = ("The program this entry points to no longer exists. It's safe to turn it off."
                   if e["verified"] == "File missing" else
                   f"{e['verified']}: this file's digital signature couldn't be confirmed. "
                   "Keep it off unless you recognise it.")
            wfill, wcol = blend(surf, c["bad"], 0.12), c["text"]
        elif m:
            why = (f"At the last sign-in it used {m['cpu']:.1f} s of processor time and {fmt_bytes(m['disk'])} "
                   f"of disk. " + ("That's light, so it's fine to keep on." if impact_level(m) == "Low" else
                                   "If you don't need it straight away, delay it: it starts a little later "
                                   "and your sign-in stays quick."))
            wfill, wcol = blend(surf, c["muted"], 0.10), c["muted"]
        else:
            why = ("Windows hasn't measured this app's startup impact. Run PRO Driver Updater as "
                   "administrator to see it." if tab.impact_info == "admin" else
                   "Windows hasn't measured this app's startup impact yet. It does after a restart.")
            wfill, wcol = blend(surf, c["muted"], 0.10), c["muted"]
        y = px(84)
        t = self.create_text(x0 + px(12), y + px(10), text=why, anchor="nw", font=(FONT, 9), fill=wcol,
                             width=x1 - x0 - px(24))
        bb = self.bbox(t)
        yb = (bb[3] if bb else y + px(50)) + px(10)
        round_rect(self, x0, y, x1, yb, px(10), fill=wfill, outline="")     # (shapes go under the text)
        y = yb + px(14)
        # buttons first, so they are in view however short the window
        wanted = tab._wanted(e)
        bh, x = px(32), x0
        buttons = [("toggle", "Turn off" if wanted else "Turn on", True)]
        if wanted:
            buttons.append(("delay", "Delay…", False))
        buttons.append(("open", "Open location", False))
        for key, label, main in buttons:
            w = self.f_b.measure(label) + px(28)
            if x + w > x1:
                x, y = x0, y + bh + px(8)
            hot = self.hover == key
            if main:
                go = blend(STARTUP_GO[0], STARTUP_GO[1], 0.5)
                round_rect(self, x, y, x + w, y + bh, bh / 2, fill=blend(go, "#ffffff", 0.12) if hot else go, outline="")
                self.create_text(x + w / 2, y + bh / 2, text=label, font=self.f_b, fill="#ffffff")
            else:
                round_rect(self, x, y, x + w, y + bh, bh / 2, fill=surf,
                           outline=c["accent"] if hot else c["border"], width=max(1, px(1.4)))
                self.create_text(x + w / 2, y + bh / 2, text=label, font=self.f_b,
                                 fill=c["accent"] if hot else c["text"])
            self._hits.append((key, x, y, x + w, y + bh))
            x += w + px(8)
        y += bh + px(20)
        # facts
        if e["id"] in tab.pending:
            starts = "Will start when you sign in (after Apply)" if wanted else "Will be off (after Apply)"
        else:
            starts = (f"{fmt_delay(e['delay'])} after sign-in" if e["enabled"] and e.get("delay")
                      else "When you sign in" if e["enabled"] else "Off")
        facts = [("Starts", starts),
                 ("Impact", f"{impact_level(m)} · {m['cpu']:.1f} s" if m else "Not measured"),
                 ("Signature", e["verified"]), ("Started from", e["source"] or "–"),
                 ("Command", e["command"] or e.get("target") or "–")]
        kx = x0 + px(100)
        for label, value in facts:
            if y > H - px(20):
                break
            self.create_text(x0, y, text=label, anchor="nw", font=(FONT, 9), fill=c["muted"])
            t = self.create_text(kx, y, text=value, anchor="nw", font=self.f_b, fill=c["text"], width=x1 - kx)
            bb = self.bbox(t)
            y = (bb[3] if bb else y + px(16)) + px(9)


class StartupToast(tk.Canvas):
    """A short note at the top of the list after Apply, with a rocket that lifts off."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0, height=tab.app.px(66))
        self.tab, self.px = tab, tab.app.px
        self.title = self.sub = ""
        self.t0, self._job, self._hide = 0.0, None, None
        self.f_t = tkfont.Font(root=self, family=HEAD, size=11, weight="bold")

    def show(self, title, sub):
        self.title, self.sub = title, sub
        w = max(self.f_t.measure(title), tkfont.Font(family=FONT, size=9).measure(sub)) + self.px(100)
        self.configure(width=w)
        self.place(relx=0.5, y=self.px(6), anchor="n")
        tk.Misc.tkraise(self)
        self.t0 = time.perf_counter()
        if self._hide:
            self.after_cancel(self._hide)
        self._hide = self.after(4200, self.place_forget)
        self._tick()

    def _tick(self):
        self._job = None
        self.redraw()
        if windows_animations_on() and time.perf_counter() - self.t0 < 4.0:
            self._job = self.after(16, self._tick)

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px = self.px
        self.delete("all")
        bg, surf = c["bg"], c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        round_rect(self, px(1), px(1), W - px(2), H - px(2), px(16), fill=surf, outline=c["border"])
        # the rocket in its window: it lifts a little and its flame flickers
        s = px(44)
        bx, by = px(12), (H - s) / 2
        round_rect(self, bx, by, bx + s, by + s, px(11), fill="#2a2560", outline="")
        t = time.perf_counter() - self.t0 if windows_animations_on() else 0.0
        lift = px(5) * min(1.0, t / 0.6) ** 2 + px(1.2) * math.sin(t * 9) * min(1.0, t)
        flick = 1 + 0.35 * math.sin(t * 31) * min(1.0, t * 2)
        cx, cy = bx + s / 2, by + s / 2 - px(1) - lift
        self.create_polygon(cx - px(4), cy + px(7), cx + px(4), cy + px(7), cx, cy + px(7) + px(7) * flick,
                            fill="#fb923c", outline="")
        for d in (-1, 1):
            self.create_polygon(cx + d * px(6), cy + px(1), cx + d * px(11), cy + px(9), cx + d * px(6), cy + px(7),
                                fill="#f43f5e", outline="")
        self.create_polygon(cx, cy - px(15), cx + px(6), cy - px(4), cx + px(6), cy + px(7), cx - px(6), cy + px(7),
                            cx - px(6), cy - px(4), fill="#f5f3ff", outline="", smooth=True)
        self.create_oval(cx - px(2.5), cy - px(5), cx + px(2.5), cy, fill="#60a5fa", outline="")
        self.create_text(bx + s + px(14), H / 2 - px(9), text=self.title, anchor="w", font=self.f_t, fill=c["text"])
        self.create_text(bx + s + px(14), H / 2 + px(12), text=self.sub, anchor="w", font=(FONT, 9), fill=c["muted"])


class StartupTab(ttk.Frame):
    """Startup apps: verify each one (file present, publisher, signature) and choose which
    ones run when you sign in. Changes are staged (the pending bar), then applied.
    Layout: the sign-in load summary, filter pills and search, then the apps grouped by
    state in one panel per group, with a details panel and the pending-changes bar on top."""

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(14), 0, 0))
        self.app, self.enabled, self.scanned, self.scanning = app, True, False, False
        self.entries, self.pending = {}, {}          # pending: id -> wanted on/off
        self.impact_info = None                      # file time of the measurement, or why there is none
        self.filter = "all"
        self.icons, self.icon_px, self._icon_job = {}, px(28), None
        self._before = None                          # sign-in load before Apply, for the toast

        self.summary = StartupSummary(self, self)
        self.summary.pack(fill="x", pady=(0, px(14)))
        # The results panel (as in the mockup): the apps grouped by state, each with a switch.
        # The older filter bar, list and details below are still built but not shown.
        self.view, self.sel_key = 0, None
        self.panel = ResultsPanel(self, app, self, "Startup apps", self._tabs(), placeholder="Search apps")
        self.panel.pack(fill="both", expand=True)
        bar = ttk.Frame(self, style="App.TFrame")
        self.btn_scan = GradientButton(bar, text="Scan again", command=self.start_scan)
        self.btn_scan.pack(side="right")
        self.search = tk.StringVar()
        self.search.trace_add("write", lambda *_a: self._render())
        self.entry = ttk.Entry(bar, textvariable=self.search, width=20)
        self.entry.pack(side="right", padx=(px(10), px(10)))
        self.hint = tk.Label(self.entry, text="Search apps", bd=0, padx=0, pady=0, cursor="xterm", font=(FONT, 10))
        self.hint.bind("<Button-1>", lambda _e: self.entry.focus_set())
        self.search.trace_add("write", lambda *_a: self._update_hint())
        self.filters = StartupFilters(bar, self)
        self.filters.pack(side="left", fill="x", expand=True)
        self.menu = tk.Menu(self, tearoff=0)

        area = tk.Frame(self, bd=0, highlightthickness=0)
        self.area = area
        self.list = StartupList(area, self)
        self.list.pack(fill="both", expand=True)
        self.details = StartupDetails(area, self)
        self.pending_bar = StartupPendingBar(area, self)
        self.toast = StartupToast(self.panel, self)        # shows over the results panel after Apply
        self.bind_all("<Escape>", lambda _e: self.details.hide(), add="+")
        # the scan screen over the whole page until the first scan has finished
        self._steps, self._abort = {}, False
        self.orb = StartupScanOrb(self)
        self.orb.place(x=0, y=0, relwidth=1, relheight=1)
        self.orb.kick()

    # ---- theming / state --------------------------------------------------
    def _update_hint(self):
        if self.search.get():
            self.hint.place_forget()
        else:
            self.hint.place(x=self.app.px(8), rely=0.5, anchor="w")

    def configure_tags(self, c):
        self.panel.apply_colors(c)
        self.area.configure(bg=c["bg"])
        try:
            self.hint.configure(bg=self.app.style.lookup("TEntry", "fieldbackground") or c["surface2"],
                                fg=c["muted"])
        except tk.TclError:
            self.hint.configure(bg=c["surface2"], fg=c["muted"])
        self._update_hint()
        self.list._imgs.clear()                      # icons are blended onto the old colours
        self._render()
        self.orb._draw()

    def set_enabled(self, enabled):
        self.enabled = enabled
        st = "normal" if enabled else "disabled"
        for w in (self.btn_scan, self.entry):
            w.configure(state=st)
        self._render()
        if self.orb.mode == "idle":
            self.orb._draw()                         # Scan dims while another task runs

    def _refresh_btn(self):
        self.pending_bar.sync()

    def _render(self):
        self.filters.redraw()
        self.list.rebuild()
        self.summary.redraw()
        self.summary.update_values()
        self.pending_bar.sync()
        self.details.refresh()
        if self.sel_key and self.sel_key not in self.entries:
            self.sel_key = None
        self.panel.set_tabs(self._tabs(), self.view)
        self.panel.refresh()

    # ---- the results panel's questions (see ResultsPanel) ---------------------------------------
    TABS = (("all", "All", "apps"), ("on", "On", "power"), ("off", "Off", "x"), ("risk", "Needs a look", "alert"))
    GROUP_ICONS = {"risk": "alert", "on": "power", "late": "clock", "off": "x"}

    def _tabs(self):
        return [(label, icon, self.filter_count(k) if self.scanned else None) for k, label, icon in self.TABS]

    def _row(self, e):
        changed = e["id"] in self.pending
        bits = [e["publisher"] or "Unknown publisher", e["source"]]
        if e.get("delay") and e["enabled"]:
            bits.append(f"starts {fmt_delay(e['delay'])} late")
        if changed:
            bits.insert(0, "changes after Apply")
        return {"key": e["id"], "title": e["name"], "sub": " \u00b7 ".join(b for b in bits if b),
                "switch": self._wanted(e), "tick": None}

    def rp_groups(self):
        k = self.TABS[self.view][0]
        shown = [e for e in self.entries.values() if self._matches(e, k)]
        out = []
        for gkey, name, _note in STARTUP_GROUPS:
            mem = sorted((e for e in shown if self.group_of(e) == gkey), key=lambda e: e["name"].lower())
            if mem:
                out.append({"key": gkey, "name": name, "icon": self.GROUP_ICONS[gkey],
                            "count": f"{len(mem)} app{'s' if len(mem) != 1 else ''}", "tick": None,
                            "rows": [self._row(e) for e in mem]})
        return out

    def rp_all(self):
        if not self.scanned:
            return None, "Not scanned yet"
        n = len(self.starters(True))
        tot = len(self.entries)
        return None, f"{n} of {tot} app{'s' if tot != 1 else ''} start at sign-in"

    def rp_selected(self):
        return self.sel_key

    def rp_tick(self, key):
        pass

    def rp_tick_group(self, gkey):
        pass

    def rp_tick_all(self):
        pass

    def rp_switch(self, key):
        self.toggle(key)

    def rp_select(self, key):
        self.sel_key = None if key == self.sel_key else key
        self.panel.refresh()

    def rp_menu(self, key, x, y):
        e = self.entries.get(key)
        if e:
            self.delay_menu(e, x, y)

    def rp_rescan(self):
        self.start_scan(quiet=True)

    def rp_busy(self):
        return self.scanning or not self.enabled or self.app.busy

    def rp_empty(self):
        return "Nothing here." if self.scanned else "Scan to see what starts with Windows."

    def rp_detail(self):
        e = self.entries.get(self.sel_key or "")
        if e is None:
            return None
        m = e.get("impact")
        wanted = self._wanted(e)
        if e["id"] in self.pending:
            starts = "When you sign in (after Apply)" if wanted else "Off (after Apply)"
        else:
            starts = (f"{fmt_delay(e['delay'])} after sign-in" if e["enabled"] and e.get("delay")
                      else "When you sign in" if e["enabled"] else "Off")
        kv = [("Publisher", e["publisher"] or "Unknown"), ("Starts", starts),
              ("Impact", f"{impact_level(m)} \u00b7 {m['cpu']:.1f} s" if m else "Not measured"),
              ("Signature", e["verified"]), ("Started from", e["source"] or "-")]
        btns = [("Turn off" if wanted else "Turn on", "power", lambda: self.toggle(e["id"])),
                ("Open file location", "folder", lambda: self.open_location(e)),
                ("Delay start", "clock", lambda: self.delay_menu(e, self.winfo_pointerx(), self.winfo_pointery()))]
        text = ""
        if e["verify_kind"] == "bad":
            text = "Its file or signature couldn't be confirmed. Keep it off unless you recognise it."
        return {"icon": "power", "title": e["name"], "sub": e["publisher"] or "",
                "tag": ("On" if wanted else "Off", "good" if wanted else "muted"), "text": text, "kv": kv,
                "buttons": btns}

    def rp_intro(self):
        return ("power", "Choose what starts with Windows", "Fewer apps at sign-in means a faster start.",
                "Switch an app off to stop it starting when you sign in. It stays installed and you can still "
                "open it yourself. Click an app to see where it starts from.")

    def rp_footer(self):
        n = len(self.pending)
        ready = self.enabled and not self.scanning
        return ("Changes take effect the next time you sign in.",
                f"{n} change{'s' if n != 1 else ''}" if self.scanned else "",
                ("Undo", bool(n and ready)), ("Apply changes", bool(n and ready)))

    def rp_secondary(self):
        self.undo_changes()

    def rp_primary(self):
        self.start_apply()

    def rp_tab(self, i):
        self.view, self.sel_key = i, None
        self.panel.list.top = 0.0
        self.panel.refresh()

    # ---- model -------------------------------------------------------------
    def _wanted(self, e):
        return self.pending.get(e["id"], e["enabled"])

    @staticmethod
    def group_of(e):
        if e["verify_kind"] == "bad":
            return "risk"
        if not e["enabled"]:
            return "off"
        return "late" if e.get("delay") else "on"

    def starters(self, wanted):
        """Apps that start the moment you sign in: as they are now, or after Apply (wanted)."""
        return [e for e in self.entries.values()
                if (self._wanted(e) if wanted else e["enabled"]) and not e.get("delay")]

    def sign_in_load(self, wanted):
        """(value, unit, measured): seconds of processor time Windows measured at sign-in
        for the apps that start then, or (not measured) how many apps start then."""
        st = self.starters(wanted)
        measured = isinstance(self.impact_info, float) and any(e.get("impact") for e in self.entries.values())
        if measured:
            return sum(e["impact"]["cpu"] for e in st if e.get("impact")), "s", True
        return float(len(st)), "apps", False

    def _matches(self, e, k):
        if k == "on":
            return self._wanted(e)
        if k == "off":
            return not self._wanted(e)
        if k == "late":
            return self._wanted(e) and bool(e.get("delay"))
        if k == "risk":
            return e["verify_kind"] == "bad"
        if k == "high":
            return impact_level(e.get("impact")) == "High"
        return True

    def filter_count(self, k):
        return sum(1 for e in self.entries.values() if self._matches(e, k))

    def set_filter(self, k):
        self.filter = k
        self._render()

    def visible(self):
        q = self.search.get().strip().lower()
        return [e for e in self.entries.values() if self._matches(e, self.filter)
                and (not q or q in e["name"].lower() or q in e["publisher"].lower() or q in e["command"].lower())]

    @staticmethod
    def _impact_score(e):
        m = e.get("impact")
        return -1.0 if not m else m["cpu"] + m["disk"] / (3 << 20)

    def _impact_note(self):
        info = self.impact_info
        if isinstance(info, float):
            when = datetime.datetime.fromtimestamp(info).strftime("%d %b %H:%M")
            return f"impact as measured by Windows at the sign-in of {when}"
        if info == "admin":
            return "run the app as administrator to see each app's measured startup impact"
        return "Windows hasn't measured startup impact yet (it does after a restart)"

    # ---- actions -----------------------------------------------------------
    def toggle(self, iid):
        e = self.entries.get(iid)
        if not self.enabled or not e:
            return
        want = not self._wanted(e)
        if want == e["enabled"]:
            self.pending.pop(iid, None)              # back to how it is now: no change
        else:
            self.pending[iid] = want
        self._render()

    def show_details(self, e):
        self.details.show(e)

    def undo_changes(self):
        self.pending.clear()
        self._render()

    def open_location(self, e=None):
        e = e or self.details.e
        if not e:
            return
        path = e["target"] if os.path.exists(e["target"]) else e.get("file", "")
        if not path or not os.path.exists(path):
            messagebox.showinfo("Open file location", "That app's file could not be found.", parent=self.app)
            return
        subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])

    # ---- delayed start ------------------------------------------------------
    DELAYS = ((60, "1 minute"), (120, "2 minutes"), (300, "5 minutes"))

    def delay_menu(self, e, x, y):
        c, m = self.app.c, self.menu
        m.delete(0, "end")
        m.configure(bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                    activeforeground=c["accent_text"], bd=0, font=(FONT, 10))
        for secs, text in self.DELAYS:
            mark = "✓  " if e.get("delay") == secs else "     "
            m.add_command(label=f"{mark}Start {text} after sign-in", command=lambda s=secs: self._delay(e, s))
        if e.get("delay"):
            m.add_separator()
            m.add_command(label="     Start straight away (remove the delay)", command=lambda: self._delay(e, 0))
        m.tk_popup(x, y)

    def _delay(self, e, secs):
        app = self.app
        if app.busy or e.get("delay", 0) == secs:
            return
        if secs and "all users" in e["source"] and not messagebox.askyesno(
                "Delay start",
                f"{e['name']} starts for every user of this PC. Delaying it switches off that "
                "entry for everyone (as Task Manager would) and starts it later for you only.\n\n"
                "Continue?", parent=app):
            return
        self.pending.pop(e["id"], None)
        app._set_busy(True, f"Changing when {e['name']} starts...")
        app.run_task(self._delay_worker, (e, secs), critical=True)

    def _delay_worker(self, e, secs):
        app = self.app
        try:
            set_startup_delay(e, secs)
            if not secs:
                set_startup_enabled(e, True)
            app.log(f"[OK]     {e['name']} will start " + (f"{fmt_delay(secs)} after sign-in" if secs
                                                         else "straight away when you sign in"))
            add_history(f"{e['name']} starts " + (f"{fmt_delay(secs)} after sign-in" if secs else "straight away again"),
                        "Delayed start", "startup",
                        {"type": "delay", "id": e["id"], "prev": int(e.get("delay") or 0)}
                        if e.get("delay") or e.get("enabled") else None)
            ok, msg = True, (f"{e['name']} now starts {fmt_delay(secs)} after you sign in." if secs
                             else f"{e['name']} starts straight away again.")
        except Exception as exc:
            app.log(f"[FAILED] {e['name']}: couldn't change its start: {exc}")
            ok, msg = False, f"Couldn't change when {e['name']} starts - see the log."
        app.ui(lambda: self._delay_done(ok, msg))

    def _delay_done(self, ok, msg):
        self.app._set_busy(False, msg, ok=ok)
        self.start_scan(quiet=True)

    # ---- scan ----------------------------------------------------------------
    def start_scan(self, quiet=False):
        """quiet: refresh the page without the scan screen (after Apply or a delay change)."""
        if self.app.busy:
            return
        self.app.set_nav_badge(self, "…", "muted")
        self.scanning, self._abort = True, False
        if not quiet:
            self._steps = {}
            self.orb.begin_scan()
        self.app._set_busy(True, "Scanning startup apps...")      # (redraws the page, greyed)
        self.app.run_task(self._scan_worker)

    def _step(self, key, result):
        self.app.ui(lambda: self._steps.__setitem__(key, result))

    def _scan_worker(self):
        self.app.log("Scanning startup apps...")
        pythoncom.CoInitialize()             # startup-folder shortcuts are read through COM
        try:
            entries, err = read_startup_entries(), None
            self._step("read", (f"{len(entries)} found", None))
            try:
                verify_startup_entries(entries)
                bad = sum(1 for e in entries if e.get("verify_kind") == "bad")
                self._step("verify", (f"{bad} need{'s' if bad == 1 else ''} a look", "bad") if bad
                           else ("All checked", "good"))
            except Exception as exc:          # list still useful without the signature check
                self.app.log(f"Could not verify startup apps: {exc}")
                self._step("verify", ("Couldn't check", "warn"))
            delays = startup_delays()         # delayed starts set up here: they do start (later)
            impact, self.impact_info = boot_impact()
            self._step("impact", ("Measured", "good") if isinstance(self.impact_info, float) else
                       ("Needs admin", "warn") if self.impact_info == "admin" else ("Not measured yet", None))
            for e in entries:
                e["impact"] = match_impact(e, impact)
                e["delay"] = delays.get(e["id"], 0)
                if e["delay"]:
                    e["enabled"] = True
        except Exception as exc:
            entries, err = [], str(exc)
            for k in ("read", "verify", "impact"):
                self._step(k, ("error", "bad"))
        finally:
            pythoncom.CoUninitialize()
        if err:
            self.app.log(f"ERROR: could not read startup apps: {err}")
        self.app.ui(lambda: self._scan_done(entries, err))

    def abort_scan(self):
        """Abort Scan: the screen goes back to its start button at once; the scan's result,
        when it comes, is dropped (reading the startup list can't be stopped half-way)."""
        self._abort = True
        self.orb.abort()

    def _scan_done(self, entries, err):
        if self._abort:
            self.scanning, self._abort = False, False
            self.app.set_nav_badge(self, str(sum(1 for e in self.entries.values() if e["enabled"]))
                                   if self.entries else None, "muted")
            self.app._set_busy(False, "Startup scan aborted.", ok=None)
            self.orb._draw()
            return
        self.scanned, self.scanning = True, False
        self.entries = {e["id"]: e for e in entries}
        self.pending = {k: v for k, v in self.pending.items()
                        if k in self.entries and self.entries[k]["enabled"] != v}
        self._render()
        todo = [(e["id"], e.get("target", "")) for e in entries if e["id"] not in self.icons and e.get("target")]
        if todo:
            threading.Thread(target=self._icon_worker, args=(todo,), daemon=True).start()
        on = sum(1 for e in entries if e["enabled"])
        bad = any(e["verify_kind"] == "bad" for e in entries)
        self.app.dash_record("startup", apps=len(entries), enabled=on, err=bool(err),
                             unverified=sum(1 for e in entries if e["verify_kind"] == "bad"))
        self.app.set_nav_badge(self, "!" if err else (str(on) if entries else None),
                               "bad" if err else ("warn" if bad else "muted"))
        if err:
            msg = "Startup scan failed - see log."
        else:
            msg = f"Found {len(entries)} startup apps, {on} enabled."
            self.app.log(msg)
            for e in entries:
                if e["verify_kind"] == "bad":
                    self.app.log(f"Check: {e['name']} - {e['verified']} ({e['target']})")
        self.app._set_busy(False, msg, ok=not err)
        if self.orb.mode == "scan":                      # the count pops up, then the page shows
            self.orb.finish(len(self.starters(False)), bool(err))

    def _icon_worker(self, todo):
        """The programs' own icons, read in the background; the list fills them in as they arrive."""
        for iid, path in todo:
            try:
                path = os.path.expandvars(path)
                rgba = extract_icon_rgba(path, 0, self.icon_px) if os.path.isfile(path) else None
            except Exception:
                rgba = None
            if rgba:
                self.app.ui(lambda iid=iid, rgba=rgba: self._got_icon(iid, rgba))

    def _got_icon(self, iid, rgba):
        self.icons[iid] = rgba
        if self._icon_job is None:                       # repaint at most ~6 times a second
            self._icon_job = self.after(160, self._icons_paint)

    def _icons_paint(self):
        self._icon_job = None
        self.list.redraw()
        self.details.redraw()

    # ---- apply -----------------------------------------------------------------
    def start_apply(self):
        app = self.app
        changes = [(self.entries[i], want) for i, want in self.pending.items() if i in self.entries]
        if app.busy or not changes:
            return
        # no confirmation: the toggles are the choice, Apply carries it out, and the toast
        # afterwards says what changed (any of it can be switched back the same way)
        before, unit, _m = self.sign_in_load(False)
        off = sum(1 for e, want in changes if not want and not e.get("delay"))
        self._before = (before, self.sign_in_load(True)[0], unit, off)     # for the toast when it's done
        app._set_busy(True, "Applying startup changes...")
        app.run_task(self._apply_worker, (changes,), critical=True)

    def _apply_worker(self, changes):
        app = self.app
        ok = failed = 0
        for e, want in changes:
            try:
                if not want and e.get("delay"):          # a delayed start switched off: its task goes too
                    set_startup_delay(e, 0)
                set_startup_enabled(e, want)
                ok += 1
                app.log(f"[OK]     {e['name']} will {'start' if want else 'no longer start'} with Windows")
                add_history(f"{e['name']} {'will start' if want else 'no longer starts'} with Windows",
                            e.get("source", ""), "startup",
                            {"type": "startup", "id": e["id"], "enabled": not want})
            except Exception as exc:
                failed += 1
                app.log(f"[FAILED] {e['name']}: {exc}")
        app.log(f"Startup changes: {ok} applied, {failed} failed.")
        app.ui(lambda: self._apply_done(ok, failed))

    def _apply_done(self, ok, failed):
        self.app._set_busy(False, f"Startup changes: {ok} applied, {failed} failed.", ok=(failed == 0))
        if failed:
            messagebox.showwarning("Startup changes",
                                   f"{ok} applied, {failed} failed - see the log for details.",
                                   parent=self.app)
        elif self._before:
            before, after, unit, off = self._before
            fmt = (lambda v: f"{v:.1f} s") if unit == "s" else (lambda v: f"{int(v)} app{'s' if int(v) != 1 else ''}")
            self.toast.show(f"{off} app{'s' if off != 1 else ''} won't slow your sign-in any more" if off
                            else "Startup changes applied",
                            f"Sign-in load {fmt(after)}, was {fmt(before)}. It takes effect the next time you sign in.")
        self._before = None
        self.pending.clear()
        self.start_scan(quiet=True)


CLEAN_TILES = {"temp": "#f59e0b", "chrome_cache": "#14b8a6", "edge_cache": "#3b82f6", "dumps": "#ef4444",
               "wer": "#8b5cf6", "recycle": "#22c55e", "chrome_cookies": "#c2853a", "edge_cookies": "#d97706"}


def fmt_clean_size(n):
    return "Zero KB" if not n else fmt_bytes(n)


def draw_tick_box(cv, x, cy, sz, state, c, px, bg=None):
    """Rounded checkbox: state 'on', 'part' (some items) or 'off'; bg: the colour behind it."""
    y0, y1 = cy - sz / 2, cy + sz / 2
    if state == "off":
        round_rect(cv, x, y0, x + sz, y1, px(5), fill=bg or c["surface"],
                   outline=blend(c["surface"], c["muted"], 0.6), width=max(1, px(1.5)))
        return
    round_rect(cv, x, y0, x + sz, y1, px(5), fill=c["accent"], outline="")
    w = max(2, px(2))
    if state == "on":
        cv.create_line(x + sz * 0.26, cy + sz * 0.02, x + sz * 0.44, cy + sz * 0.2, x + sz * 0.76, cy - sz * 0.2,
                       fill="#ffffff", width=w, capstyle="round", joinstyle="round")
    else:
        cv.create_line(x + sz * 0.28, cy, x + sz * 0.72, cy, fill="#ffffff", width=w, capstyle="round")


def draw_clean_icon(cv, tid, cx, cy, s, px):
    """Coloured app-style tile with a white symbol for each cleaner category."""
    col = CLEAN_TILES.get(tid, "#64748b")
    round_rect(cv, cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2, s * 0.26, fill=col, outline="")
    w, r = max(2, px(2)), s * 0.27
    if tid == "temp":                                            # clock
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline="#ffffff", width=w)
        cv.create_line(cx, cy, cx, cy - r * 0.6, cx + r * 0.45, cy - r * 0.15 + r * 0.15,
                       fill="#ffffff", width=w, capstyle="round", joinstyle="round")
    elif tid.endswith("_cache"):                                 # globe
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline="#ffffff", width=w)
        cv.create_oval(cx - r * 0.45, cy - r, cx + r * 0.45, cy + r, outline="#ffffff", width=max(1, w - 1))
        cv.create_line(cx - r, cy, cx + r, cy, fill="#ffffff", width=max(1, w - 1))
    elif tid == "dumps":                                         # lightning bolt
        cv.create_polygon(cx + r * 0.25, cy - r * 1.1, cx - r * 0.65, cy + r * 0.15, cx - r * 0.05, cy + r * 0.15,
                          cx - r * 0.3, cy + r * 1.1, cx + r * 0.7, cy - r * 0.2, cx + r * 0.08, cy - r * 0.2,
                          fill="#ffffff", outline="")
    elif tid == "wer":                                           # report with "!"
        round_rect(cv, cx - r * 0.8, cy - r * 1.05, cx + r * 0.8, cy + r * 1.05, px(3), fill="#ffffff", outline="")
        cv.create_text(cx, cy, text="!", fill=col, font=(HEAD, max(8, int(s / px(4.2))), "bold"))
    elif tid == "recycle":                                       # bin
        cv.create_line(cx - r, cy - r * 0.6, cx + r, cy - r * 0.6, fill="#ffffff", width=w, capstyle="round")
        cv.create_line(cx - r * 0.3, cy - r * 0.9, cx + r * 0.3, cy - r * 0.9, fill="#ffffff", width=w, capstyle="round")
        cv.create_polygon(cx - r * 0.75, cy - r * 0.35, cx + r * 0.75, cy - r * 0.35, cx + r * 0.6, cy + r,
                          cx - r * 0.6, cy + r, fill="#ffffff", outline="")
    else:                                                        # cookie
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, fill="#ffffff", outline="")
        for dx, dy in ((-0.35, -0.3), (0.3, -0.1), (-0.1, 0.4), (0.45, 0.45)):
            cv.create_oval(cx + dx * r - r * 0.13, cy + dy * r - r * 0.13, cx + dx * r + r * 0.13,
                           cy + dy * r + r * 0.13, fill=col, outline="")


def draw_item_icon(cv, kind, cx, cy, s, px):
    """Small blue folder (or file / bin / cookie) in front of each listed item."""
    if kind in ("folder", "files"):
        top, body = "#60a5fa", "#3b82f6"
        cv.create_polygon(cx - s * 0.5, cy - s * 0.32, cx - s * 0.12, cy - s * 0.32, cx - s * 0.02, cy - s * 0.2,
                          cx + s * 0.5, cy - s * 0.2, cx + s * 0.5, cy - s * 0.05, cx - s * 0.5, cy - s * 0.05,
                          fill=top, outline="")
        round_rect(cv, cx - s * 0.5, cy - s * 0.17, cx + s * 0.5, cy + s * 0.38, px(2), fill=body, outline="")
        if kind == "files":
            cv.create_line(cx - s * 0.25, cy + s * 0.1, cx + s * 0.25, cy + s * 0.1, fill="#dbeafe", width=1)
    elif kind == "file":
        cv.create_polygon(cx - s * 0.32, cy - s * 0.42, cx + s * 0.12, cy - s * 0.42, cx + s * 0.32, cy - s * 0.22,
                          cx + s * 0.32, cy + s * 0.42, cx - s * 0.32, cy + s * 0.42, fill="#93c5fd", outline="")
    elif kind == "bin":
        cv.create_line(cx - s * 0.4, cy - s * 0.25, cx + s * 0.4, cy - s * 0.25, fill="#22c55e", width=max(2, px(2)))
        cv.create_polygon(cx - s * 0.3, cy - s * 0.15, cx + s * 0.3, cy - s * 0.15, cx + s * 0.24, cy + s * 0.42,
                          cx - s * 0.24, cy + s * 0.42, fill="#22c55e", outline="")
    else:
        cv.create_oval(cx - s * 0.38, cy - s * 0.38, cx + s * 0.38, cy + s * 0.38, fill="#d97706", outline="")


# The category icons (flat KIE art, art/cleanup). The browser rows show the browser's own icon
# (read from the installed chrome.exe / msedge.exe); the cookie rows add a small cookie to it.
# Without the browser, the cache rows show the globe and the cookie rows the cookie.
CLEAN_ART = {"temp": "temp", "wer": "reports", "dumps": "dumps", "recycle": "recycle",
             "chrome_cache": "web", "edge_cache": "web", "chrome_cookies": "cookie", "edge_cookies": "cookie"}
_BROWSER_ICONS = {}             # exe -> sprite key, None (not found) or "busy"
_CLEAN_ART_OK = []


def clean_art_ok():
    """True if every category picture can be read (else the drawn tiles stand in)."""
    if not _CLEAN_ART_OK:
        try:
            _CLEAN_ART_OK.append(all(png_rgba_decode(base64.b64decode(CLEANUP_ART[k]["icon"]["png"]))
                                     for k in set(CLEAN_ART.values())))
        except Exception:
            _CLEAN_ART_OK.append(False)
    return _CLEAN_ART_OK[0]


def app_exe_path(exe):
    """Full path of an installed program's exe (Windows' 'App Paths' list), or None."""
    try:
        import winreg
    except ImportError:
        return None
    sub = "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + exe
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for view in (0, winreg.KEY_WOW64_32KEY):
            try:
                with winreg.OpenKey(hive, sub, 0, winreg.KEY_READ | view) as k:
                    path = os.path.expandvars(str(winreg.QueryValueEx(k, "")[0]).strip().strip('"'))
                if os.path.isfile(path):
                    return path
            except OSError:
                continue
    return None


def browser_icon_key(exe, app, on_ready):
    """Sprite key of an installed browser's own icon, or None while it is being read (then
    on_ready() is called once it is) or if the browser isn't there."""
    got = _BROWSER_ICONS.get(exe)
    if got == "busy":
        return None
    if exe in _BROWSER_ICONS:
        return got
    _BROWSER_ICONS[exe] = "busy"

    def work():
        key = None
        try:
            path = app_exe_path(exe)
            rgba = extract_icon_rgba(path, 0, 256) if path else None
            if rgba:
                RUNTIME_SPRITES["app:" + exe] = base64.b64encode(png_rgba_encode(256, 256, rgba)).decode("ascii")
                key = ("app:" + exe, "icon")
        except Exception:
            key = None

        def done():
            _BROWSER_ICONS[exe] = key
            if key:
                on_ready()
        app.ui(done)
    threading.Thread(target=work, daemon=True).start()
    return None


def paint_clean_icon(cv, tid, cx, cy, s, px, bg, app):
    """A category's icon, centred at (cx, cy), s across, on a canvas drawing anti-aliased
    (see aa_drawn); bg: the colour behind it (the ring round the cookie badge)."""
    p = getattr(cv, "_aa_p", None)
    if p is None or not clean_art_ok():
        draw_clean_icon(cv, tid, cx, cy, s, px)
        return
    exe = PROCESS_FOR.get(tid)
    key = browser_icon_key(exe, app, cv.redraw) if exe else None
    if key is None:
        p.sprite((CLEAN_ART[tid], "icon"), cx - s / 2, cy - s / 2, s)
        return
    p.sprite(key, cx - s / 2, cy - s / 2, s)
    if tid.endswith("_cookies"):                     # a small cookie on the browser's corner
        b = s * 0.56
        bx, by = cx + s / 2 - b * 0.62, cy + s / 2 - b * 0.62
        ring = b / 2 + max(1.5, px(2))
        p.oval(bx - ring, by - ring, bx + ring, by + ring, fill=bg)
        p.sprite(("cookie", "icon"), bx - b / 2, by - b / 2, b)


def faded_palette(c, base, a):
    """The palette c with every colour a of the way from base (a=0: all base, 1: as is)."""
    if a >= 1:
        return c
    return {k: blend(base, v, a) if isinstance(v, str) and v.startswith("#") and len(v) == 7 else v
            for k, v in c.items()}


class EnterAnim:
    """For a list canvas: after a tab switch its rows rise into place and fade in, one after
    another (call enter()). The canvas's redraw asks enter_fx(n) for row n: (alpha, drop)."""

    ENTER_S, ENTER_STAGGER, ENTER_MAX = 0.26, 0.028, 12
    redraw: "typing.Any"
    after: "typing.Any"
    if typing.TYPE_CHECKING:
        def __init__(self, *a: typing.Any, **k: typing.Any) -> None: ...
    px: "typing.Any"

    def enter(self):
        self._enter_t0 = time.perf_counter() if windows_animations_on() else None
        if getattr(self, "_enter_job", None) is None:
            self._enter_step()

    def _enter_step(self):
        self._enter_job = None
        t0 = getattr(self, "_enter_t0", None)
        if t0 is not None and time.perf_counter() - t0 > self.ENTER_S + self.ENTER_STAGGER * self.ENTER_MAX:
            self._enter_t0 = t0 = None
        self.redraw()
        if t0 is not None:
            self._enter_job = self.after(frame_delay(t0, 16), self._enter_step)

    def enter_fx(self, n):
        t0 = getattr(self, "_enter_t0", None)
        if t0 is None:
            return 1.0, 0.0
        k = (time.perf_counter() - t0 - self.ENTER_STAGGER * min(n, self.ENTER_MAX)) / self.ENTER_S
        k = max(0.0, min(1.0, k))
        e = 1 - (1 - k) ** 3
        return e, self.px(18) * (1 - e)


class ResultsList(EnterAnim, tk.Canvas):
    """The grouped tick list on the left of a results panel (the mockup's layout): a top row
    ('Select all', or a short line) with a round rescan button, then groups that fold up,
    each with an icon, a count and its rows. A row: a tick box (or a switch on the right),
    its name over a short line, and a value on the right. Only the rows in view are drawn,
    so long lists stay quick.

    The page supplies everything through `src` (see ResultsPanel)."""

    ALL_H, GROUP_H, ROW_H = 56, 50, 60

    def __init__(self, parent, panel):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.panel, self.app, self.px = panel, panel.app, panel.app.px
        self._aa_p = None
        self.hover, self.shut, self.top = None, set(), 0.0
        self.hot_more = None                              # the row whose "..." button is pointed at
        self._rows = []
        self._imgs = {}                                   # row icons, blended onto their row colour
        self.f_b = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_n = tkfont.Font(root=self, family=FONT, size=10)
        self.f_s = tkfont.Font(root=self, family=FONT, size=8)
        self.f_sz = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.f_em = tkfont.Font(root=self, family=FONT, size=8)
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)
        self.bind("<Button-3>", self._menu)
        self.bind("<MouseWheel>", self._wheel)
        self.configure(takefocus=1)
        for key, fn in (("<Up>", lambda: self._key_move(-1)), ("<Down>", lambda: self._key_move(1)),
                        ("<Prior>", lambda: self._key_move(-8)), ("<Next>", lambda: self._key_move(8)),
                        ("<Home>", lambda: self._key_move(-10 ** 6)), ("<End>", lambda: self._key_move(10 ** 6)),
                        ("<space>", self._key_tick), ("<Return>", self._key_open),
                        ("<Left>", lambda: self.panel.head.go_tab(-1)), ("<Right>", lambda: self.panel.head.go_tab(1)),
                        ("<Control-a>", self._key_all), ("<Control-A>", self._key_all),
                        ("<App>", self._key_menu), ("<Shift-F10>", self._key_menu)):
            self.bind(key, lambda _e, f=fn: (f(), "break")[1])
        self._kbd = False                                 # the highlight came from the keyboard

    # ---- keyboard ----------------------------------------------------------------
    def _row_keys(self):
        return [(key, data) for kind, key, _h, data in self._layout() if kind == "row"]

    def _key_move(self, step):
        rows = self._row_keys()
        if not rows:
            return
        keys = [k for k, _d in rows]
        cur = self.hover[1] if self.hover and self.hover[0] == "row" and self.hover[1] in keys else None
        i = 0 if cur is None and step > 0 else len(keys) - 1 if cur is None else \
            max(0, min(len(keys) - 1, keys.index(cur) + step))
        self._kbd, self.hot_more = True, None
        self._scroll_to(keys[i])
        self._set_hover(("row", keys[i]))

    def _scroll_to(self, key):
        """Scroll just enough to show the row."""
        y = 0
        for kind, k, h, _d in self._layout():
            if kind == "row" and k == key:
                H = self.winfo_height()
                if y < self.top:
                    self.top = float(y)
                elif y + h > self.top + H:
                    self.top = float(y + h - H)
                self.redraw()
                return
            y += h

    def _key_row(self):
        if not (self.hover and self.hover[0] == "row"):
            return None
        return next(((k, d) for k, d in self._row_keys() if k == self.hover[1]), None)

    def _key_tick(self):
        r = self._key_row()
        if r is None:
            return
        key, data = r
        if data.get("tick") is not None:
            self.panel.src.rp_tick(key)
        elif data.get("switch") is not None:
            self.panel.src.rp_switch(key)

    def _key_open(self):
        r = self._key_row()
        if r is None:
            return
        key, data = r
        src = self.panel.src
        if data.get("more") and hasattr(src, "rp_more"):
            src.rp_more(key)
        else:
            src.rp_select(key)

    def _key_all(self):
        src = self.panel.src
        if src.rp_all()[0] is not None:
            src.rp_tick_all()

    def _key_menu(self):
        r = self._key_row()
        if r is None or not hasattr(self.panel.src, "rp_menu"):
            return
        for kind, key, y0, y1, _d in self._rows:
            if kind == "row" and key == r[0]:
                self.panel.src.rp_menu(key, self.winfo_rootx() + self.px(120), self.winfo_rooty() + int(y1))
                return

    def rebuild(self, keep_top=True):
        if not keep_top:
            self.top = 0.0
        self.redraw()

    def _layout(self):
        """[(kind, key, height, data)] of everything in the list, folded groups closed."""
        px, src = self.px, self.panel.src
        out: "list[tuple[str, typing.Any, int, dict]]" = [("all", None, px(self.ALL_H), {})]
        for g in self.panel.groups():
            out.append(("group", g["key"], px(self.GROUP_H), g))
            if g["key"] not in self.shut:
                out += [("row", r["key"], px(self.ROW_H), r) for r in g["rows"]]
        return out

    def _content_h(self, lay=None):
        return sum(h for _k, _key, h, _d in (lay if lay is not None else self._layout()))

    def _wheel(self, e):
        room = max(0, self._content_h() - self.winfo_height())
        self.top = max(0.0, min(room, self.top - (e.delta / 120) * self.px(self.ROW_H) * 1.5))
        self.redraw()

    def _hit(self, y):
        for kind, key, y0, y1, data in self._rows:
            if y0 <= y < y1:
                return kind, key, data
        return None

    def _set_hover(self, h):
        h = h[:2] if h else None
        if h != self.hover:
            self.hover = h
            self.configure(cursor="hand2" if h else "")
            self.redraw()

    def _row_icon(self, key, rgba, size, bg):
        """A program's icon blended onto its row's colour (cached per colour)."""
        k = (key, bg, size)
        img = self._imgs.get(k)
        if img is None:
            if len(self._imgs) > 600:
                self._imgs.clear()
            img = self._imgs[k] = rgba_to_photo(self, rgba, size, bg)
        return img

    MORE_W = 60                                           # room for the round "..." button

    def _col_xs(self, W):
        """{column key: (x, width)} for a table, laid out leftwards from the "..." button."""
        px, right, out = self.px, W - self.px(self.MORE_W), {}
        cols: "list[tuple[str, str, int]]" = list(self.panel.cols or [])
        # on a narrow list the columns shrink, so the names always keep about 40 % of the row
        room = right - px(130)
        total = sum(px(w) for _t, _k, w in cols)
        k = min(1.0, 0.6 * room / total) if total else 1.0
        for _t, key, w in reversed(cols):
            right -= px(w) * k
            out[key] = (right, px(w) * k)
        return out

    def _on_more(self, h, x):
        return bool(h and h[0] == "row" and h[2].get("more") and x > self.winfo_width() - self.px(self.MORE_W))

    def _motion(self, e):
        self._kbd = False
        h = self._hit(e.y)
        more = h[1] if self._on_more(h, e.x) else None
        if more != self.hot_more:
            self.hot_more = more
            self.hover = None                                 # (forces the redraw below)
        self._set_hover(h)

    def _click(self, e):
        self.focus_set()                                  # so the arrow keys work here next
        h = self._hit(e.y)
        if h is None:
            return
        kind, key, data = h
        src, px, W = self.panel.src, self.px, self.winfo_width()
        if self._on_more(h, e.x) and hasattr(src, "rp_more"):
            src.rp_more(key)
            return
        if kind == "all":
            if e.x > W - px(56):
                if not src.rp_busy():
                    src.rp_rescan()
            elif src.rp_all()[0] is not None:
                src.rp_tick_all()
        elif kind == "group":
            if e.x < px(46) and data.get("tick") is not None:
                src.rp_tick_group(key)
            else:
                self.shut.symmetric_difference_update({key})
                self.redraw()
        else:
            if data.get("switch") is not None and e.x > W - px(78):
                src.rp_switch(key)
            elif data.get("tick") is not None and e.x < px(84):
                src.rp_tick(key)
            else:
                src.rp_select(key)

    def _menu(self, e):
        h = self._hit(e.y)
        if h and h[0] == "row" and hasattr(self.panel.src, "rp_menu"):
            self.panel.src.rp_menu(h[1], e.x_root, e.y_root)

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px, src = self.px, self.panel.src
        self.delete("all")
        W, H = self.winfo_width(), self.winfo_height()
        base = blend(c["surface"], c["bg"], 0.45)
        self.configure(bg=base)
        if W < 50:
            return
        lay = self._layout()
        total = self._content_h(lay)
        self.top = max(0.0, min(self.top, max(0, total - H)))
        hair = blend(base, c["text"], 0.08)
        hi = c.get("side_hi", c["accent"])
        sel = src.rp_selected()
        self._rows = []
        y = -self.top
        c0, hair0, hi0, n_in = c, hair, hi, 0
        for kind, key, h, data in lay:
            if y + h < 0 or y > H:                      # out of view: only its place is kept
                self._rows.append((kind, key, y, y + h, data))
                y += h
                continue
            y_real = y
            if kind != "all":                           # (rising into place after a tab switch)
                a, drop = self.enter_fx(n_in)
                n_in += 1
                c, hair, hi = faded_palette(c0, base, a), blend(base, hair0, a), blend(base, hi0, a)
                y += drop
            cy = y + h / 2
            hov = self.hover == (kind, key)
            if kind == "all":
                if hov:
                    self.create_rectangle(0, y, W, y + h, fill=blend(base, c["text"], 0.03), outline="")
                state, text = src.rp_all()
                tx = px(22)
                if state is not None:
                    draw_tick_box(self, px(22), cy, px(20), state, c, px, bg=base)
                    tx = px(56)
                cols = self.panel.cols
                xs = self._col_xs(W) if cols else {}
                room = (xs[cols[0][1]][0] - px(16) if cols else W - px(70)) - tx
                self.create_text(tx, cy, anchor="w", text=fit_text(text, self.f_n, room), font=self.f_n,
                                 fill=c["text"])
                for ctitle, ck, _w in cols or ():
                    x, cw = xs[ck]
                    if self.f_n.measure(ctitle) > cw - px(10):   # e.g. "Current version" -> "Current"
                        ctitle = ctitle.split()[0]
                    self.create_text(x, cy, anchor="w", text=fit_text(ctitle, self.f_n, cw - px(8)), font=self.f_n,
                                     fill=blend(base, c["text"], 0.72))
                rx, rr = W - px(32), px(15)
                ready = not src.rp_busy()
                self.create_oval(rx - rr, cy - rr, rx + rr, cy + rr, fill=base,
                                 outline=blend(base, c["accent"], 0.55 if ready else 0.25), width=max(1.0, px(1.2)))
                draw_info_icon(self, "refresh", rx, cy, px(16), blend(base, c["accent"], 1.0 if ready else 0.4))
            elif kind == "group":
                band = blend(base, c["text"], 0.1 if hov else 0.075)
                self.create_rectangle(0, y, W, y + h, fill=band, outline="")
                self.create_line(0, y, W, y, fill=hair, width=1)
                x = px(22)
                if data.get("tick") is not None:
                    draw_tick_box(self, px(22), cy, px(20), data["tick"], c, px, bg=band)
                    x = px(56)
                draw_info_icon(self, data.get("icon", "grid"), x + px(9), cy, px(19), hi)
                tx = x + px(32)
                room = W - px(52) - tx                       # clear of the fold arrow
                cw = self.f_em.measure(data["count"]) + px(8) if data.get("count") else 0
                name = fit_text(data["name"], self.f_b, room - cw)
                self.create_text(tx, cy, anchor="w", text=name, font=self.f_b, fill=c["text"])
                if cw and self.f_b.measure(name) + cw <= room:
                    self.create_text(tx + self.f_b.measure(name) + px(8), cy + px(1), anchor="w",
                                     text=data["count"], font=self.f_em, fill=c["muted"])
                draw_info_icon(self, "chev_right" if key in self.shut else "chev_down", W - px(30), cy, px(18), c["text"])
            else:
                on = key == sel
                fill = (blend(base, c["accent"], 0.17) if on else
                        blend(base, c["text"], 0.065 if hov else 0.04))
                self.create_rectangle(0, y, W, y + h, fill=fill, outline="")
                self.create_line(0, y, W, y, fill=hair, width=1)
                if on:
                    self.create_rectangle(0, y, px(3), y + h, fill=c["accent"], outline="")
                if hov and self._kbd:                    # the keyboard cursor: a clear accent outline
                    t = max(1.0, px(1.6))
                    self.create_rectangle(px(3), y + px(3), W - px(3), y + h - px(3), outline=c["accent"], width=t)
                if data.get("tick") is not None:
                    draw_tick_box(self, px(58), cy, px(20), data["tick"], c, px, bg=fill)
                tx = px(91)
                if "img" in data:                            # the program's own icon (or its initial)
                    isz = data.get("img_px") or px(28)
                    ix = tx + isz / 2
                    if data.get("img"):
                        self.create_image(ix, cy, image=self._row_icon(key, data["img"], isz, fill))
                    else:
                        round_rect(self, ix - isz / 2, cy - isz / 2, ix + isz / 2, cy + isz / 2, px(7),
                                   fill=blend(fill, c["accent"], 0.22), outline="")
                        letter = next((ch for ch in data["title"] if ch.isalnum()), "?").upper()
                        self.create_text(ix, cy, text=letter, font=self.f_b, fill=hi)
                    tx += isz + px(13)
                right_w = 0
                more_w = 0
                if data.get("more"):                         # the round "..." button
                    mx, mr = W - px(34), px(15)
                    hot = self.hot_more == key
                    self.create_oval(mx - mr, cy - mr, mx + mr, cy + mr, fill=blend(fill, c["text"], 0.08 if hot else 0.0),
                                     outline=blend(fill, c["text"], 0.75 if hot else 0.45), width=max(1.0, px(1.4)))
                    for dx in (-px(5.5), 0, px(5.5)):
                        dr = px(1.6)
                        self.create_oval(mx + dx - dr, cy - dr, mx + dx + dr, cy + dr, fill=c["text"], outline="")
                    more_w = px(self.MORE_W) - px(22)
                cols = self.panel.cols if data.get("cols") is not None else None
                if cols:                                     # a table row: a value under each column
                    xs = self._col_xs(W)
                    for _t, ck, _w in cols:
                        v = data["cols"].get(ck)
                        x, cw = xs[ck]
                        if isinstance(v, tuple) and v and v[0] == "dots":
                            _d, n, word = v
                            step, r = px(13), px(3.8)
                            for d in range(3):
                                dx = x + r + d * step
                                self.create_oval(dx - r, cy - r, dx + r, cy + r, outline="",
                                                 fill=c["warn"] if d < n else blend(fill, c["text"], 0.2))
                            wx = x + 2 * step + 2 * r + px(8)
                            self.create_text(wx, cy, anchor="w", text=fit_text(word, self.f_n, x + cw - px(10) - wx),
                                             font=self.f_n, fill=c["text"])
                        elif v:
                            self.create_text(x, cy, anchor="w", text=fit_text(str(v), self.f_n, cw - px(12)),
                                             font=self.f_n, fill=c["text"])
                    right_w = W - px(22) - more_w - (xs[cols[0][1]][0] - px(16))
                elif data.get("switch") is not None:
                    draw_switch(self, W - px(22) - px(38), cy, px(38), px(22), 1.0 if data["switch"] else 0.0, c, fill)
                    right_w = px(38)
                elif data.get("right"):
                    col = c.get(data.get("right_col") or "", None) or blend(fill, c["text"], 0.85)
                    right = fit_text(data["right"], self.f_sz, (W - tx) * 0.42)
                    self.create_text(W - px(22) - more_w, cy, anchor="e", text=right, font=self.f_sz, fill=col)
                    right_w = self.f_sz.measure(right)
                room = W - px(22) - more_w - right_w - px(14) - tx
                title_col = blend(fill, c["text"], 0.55) if data.get("dim") else c["text"]
                if data.get("sub"):
                    self.create_text(tx, cy - px(9), anchor="w", text=fit_text(data["title"], self.f_n, room),
                                     font=self.f_n, fill=title_col)
                    self.create_text(tx, cy + px(10), anchor="w", text=fit_text(data["sub"], self.f_s, room),
                                     font=self.f_s, fill=blend(fill, c["muted"], 0.8))
                else:
                    self.create_text(tx, cy, anchor="w", text=fit_text(data["title"], self.f_n, room),
                                     font=self.f_n, fill=title_col)
            y = y_real
            self._rows.append((kind, key, y, y + h, data))
            y += h
        c, hair, hi = c0, hair0, hi0
        if y < H:
            self.create_line(0, y, W, y, fill=hair, width=1)
            if len(lay) == 1:                           # nothing in the list
                msg = src.rp_empty()
                if msg:
                    self.create_text(W / 2, y + px(50), text=msg, font=self.f_n, fill=c["muted"], width=W - px(40),
                                     justify="center")
        if total > H:
            th = max(px(30), H * H / total)
            ty = (H - th) * (self.top / max(1, total - H))
            self.create_line(W - px(4), ty + px(4), W - px(4), ty + th - px(4), fill=blend(base, c["text"], 0.25),
                             width=max(3, px(4)), capstyle="round")


class ResultsDetail(tk.Canvas):
    """The right side of a results panel: an intro until a row is picked (an icon, a heading
    and two short paragraphs, centred), then that row's details: a round badge, the name, a
    line under it and a value on the right; a paragraph; label / value pairs; buttons; and
    an optional list of sub-items."""

    def __init__(self, parent, panel):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.panel, self.app, self.px = panel, panel.app, panel.app.px
        self._aa_p = None
        self.top, self._btns, self.hot = 0.0, [], None
        self._h = 0
        self.f_h = tkfont.Font(root=self, family=FONT, size=14, weight="bold")
        self.f_t = tkfont.Font(root=self, family=FONT, size=13, weight="bold")
        self.f_p = tkfont.Font(root=self, family=FONT, size=10)
        self.f_s = tkfont.Font(root=self, family=FONT, size=8)
        self.f_k = tkfont.Font(root=self, family=FONT, size=10)
        self.f_v = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_btn = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hot(None))
        self.bind("<Button-1>", self._click)
        self.bind("<MouseWheel>", self._wheel)

    def _wheel(self, e):
        room = max(0, self._h - self.winfo_height())
        self.top = max(0.0, min(room, self.top - (e.delta / 120) * self.px(60)))
        self.redraw()

    def _hit(self, x, y):
        return next((i for i, (x0, y0, x1, y1, _cmd) in enumerate(self._btns) if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hot(self, i):
        if i != self.hot:
            self.hot = i
            self.configure(cursor="hand2" if i is not None else "")
            self.redraw()

    def _motion(self, e):
        self._set_hot(self._hit(e.x, e.y))

    def _click(self, e):
        i = self._hit(e.x, e.y)
        if i is not None:
            self._btns[i][4]()

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        p = self._aa_p
        if not c or p is None:
            return
        px, src = self.px, self.panel.src
        self.delete("all")
        bg = c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 80:
            return
        hi = c.get("side_hi", c["accent"])
        L, R = px(34), W - px(34)
        self._btns = []
        d = src.rp_detail()
        if d is None:                                   # the intro, centred
            icon, head, p1, p2 = src.rp_intro()
            parts = []
            y = 0
            parts.append(("icon", y))
            y += px(70)
            parts.append(("head", y))
            y += px(40)
            ids = []
            for k, text in enumerate((p1, p2)):
                if text:
                    t = self.create_text(W / 2, y, anchor="n", text=text, font=self.f_p, width=min(R - L, px(520)),
                                         justify="center", fill=c["text"] if k == 0 else c["muted"])
                    b = self.bbox(t)
                    ids.append(t)
                    y += (b[3] - b[1] if b else px(20)) + px(10)
            total = y
            off = max(px(20), (H - total) / 2)
            for t in ids:
                self.move(t, 0, off)
            draw_info_icon(self, icon, W / 2, off + px(26), px(46), hi)
            f_head = self.f_h
            if f_head.measure(head) > R - L:            # a narrow pane: a size smaller, on one line
                f_head = self.__dict__.get("_f_h_small") or tkfont.Font(root=self, family=FONT, size=11, weight="bold")
                self._f_h_small = f_head
            self.create_text(W / 2, off + px(70) + px(14), text=fit_text(head, f_head, R - L), font=f_head,
                             fill=c["text"])
            btns = src.rp_intro_buttons() if hasattr(src, "rp_intro_buttons") else []
            if btns:                                    # centred under the paragraphs
                bh, gap = px(38), px(10)
                ws = [self.f_btn.measure(b[0]) + px(54) for b in btns]
                x = W / 2 - (sum(ws) + gap * (len(ws) - 1)) / 2
                by = off + total + px(8)
                for (label, icon, cmd), bw in zip(btns, ws):
                    i = len(self._btns)
                    draw_pill_button(p, x, by, x + bw, by + bh, "", self.f_btn, self, c, bg, "outline", True,
                                     1.0 if self.hot == i else 0.0)
                    draw_info_icon(self, icon, x + px(22), by + bh / 2, px(15), c["text"])
                    self.create_text(x + px(36), by + bh / 2, anchor="w", text=label, font=self.f_btn, fill=c["text"])
                    self._btns.append((x, by, x + bw, by + bh, cmd))
                    x += bw + gap
            self._h = 0
            return
        y = px(26) - self.top
        # the header: a round badge, the name, a line under it, and a value or a tag on the right
        r, cy = px(18), y + px(20)
        self.create_oval(L, cy - r, L + 2 * r, cy + r, fill=blend(bg, c["accent"], 0.16), outline="")
        draw_info_icon(self, d.get("icon", "grid"), L + r, cy, px(17), hi)
        right_w = 0
        if d.get("right"):
            self.create_text(R, cy, anchor="e", text=d["right"], font=self.f_t, fill=c["text"])
            right_w = self.f_t.measure(d["right"]) + px(16)
        elif d.get("tag"):
            text, key = d["tag"]
            col = c.get(key, c["muted"])
            tw = self.f_s.measure(text) + px(30)
            th = px(24)
            p.line((R - tw + th / 2, cy, R - th / 2, cy), blend(bg, col, 0.32), th, cap="round")
            p.line((R - tw + th / 2, cy, R - th / 2, cy), blend(bg, col, 0.1), th - 2 * max(1.0, px(1)), cap="round")
            self.create_oval(R - tw + px(11) - px(3), cy - px(3), R - tw + px(11) + px(3), cy + px(3), fill=col, outline="")
            self.create_text(R - tw + px(19), cy, anchor="w", text=text, font=self.f_s, fill=col)
            right_w = tw + px(16)
        tx = L + 2 * r + px(14)
        room = R - right_w - tx
        self.create_text(tx, cy - (px(9) if d.get("sub") else 0), anchor="w",
                         text=fit_text(d["title"], self.f_t, room), font=self.f_t, fill=c["text"])
        if d.get("sub"):
            self.create_text(tx, cy + px(12), anchor="w", text=fit_text(d["sub"], self.f_s, room), font=self.f_s,
                             fill=c["muted"])
        y = cy + r + px(20)
        if d.get("text"):
            t = self.create_text(L, y, anchor="nw", text=d["text"], font=self.f_p, width=R - L, fill=c["muted"])
            b = self.bbox(t)
            y = (b[3] if b else y) + px(14)
        for k, v in d.get("kv", ()):
            self.create_text(L, y + px(14), anchor="w", text=k, font=self.f_k, fill=c["muted"])
            vt = fit_text(str(v), self.f_v, (R - L) * 0.62)
            self.create_text(R, y + px(14), anchor="e", text=vt, font=self.f_v, fill=c["text"])
            y += px(30)
        if d.get("buttons"):
            y += px(14)
            x = L
            bh = px(38)
            for label, icon, cmd in d["buttons"]:
                bw = self.f_btn.measure(label) + px(54)
                if x + bw > R and x > L:                 # wrap onto another line
                    x, y = L, y + bh + px(10)
                i = len(self._btns)
                draw_pill_button(p, x, y, x + bw, y + bh, "", self.f_btn, self, c, bg, "outline", True,
                                 1.0 if self.hot == i else 0.0)
                draw_info_icon(self, icon, x + px(22), y + bh / 2, px(15), c["text"])
                self.create_text(x + px(36), y + bh / 2, anchor="w", text=label, font=self.f_btn, fill=c["text"])
                self._btns.append((x, y, x + bw, y + bh, cmd))
                x += bw + px(10)
            y += bh + px(10)
        for icon, name, amt in d.get("items", ()):
            y += px(4)
            rr = px(14)
            iy = y + px(22)
            self.create_oval(L, iy - rr, L + 2 * rr, iy + rr, fill=blend(bg, c["accent"], 0.16), outline="")
            draw_info_icon(self, icon, L + rr, iy, px(14), hi)
            aw = self.f_v.measure(amt) if amt else 0
            self.create_text(L + 2 * rr + px(14), iy, anchor="w", text=fit_text(name, self.f_v, R - L - 2 * rr - aw - px(30)),
                             font=self.f_v, fill=c["text"])
            if amt:
                self.create_text(R, iy, anchor="e", text=amt, font=self.f_v, fill=c["text"])
            y += px(44)
            self.create_line(L, y, R, y, fill=blend(bg, c["text"], 0.06), width=1)
        self._h = y + self.top + px(20)


class DriverResults:
    """The Drivers page's results panel (see ResultsPanel): available updates grouped by the
    kind of device, the installed drivers, and the Intel Wi-Fi check. It reads the page's
    own state (app.updates, app.selected, the install status per row) and calls its actions."""

    TABS = ("Updates", "Installed", "Intel Wi-Fi")

    def __init__(self, app):
        self.app = app
        self.view, self.sel = 0, None
        self.counts = {}                                   # tab index -> text after its name

    # ---- helpers ----
    def _upd_rows(self):
        a = self.app
        out = []
        for iid, u in a.updates.items():
            name, detail, date, size = driver_row(u)
            out.append((iid, u, name, detail, date, size, driver_kind(u.get("klass"))))
        return out

    def tabs(self):
        icons = ("down", "chip", "wifi" if False else "globe")
        out = []
        for i, label in enumerate(self.TABS):
            t = self.counts.get(i, "")
            out.append((label, icons[i], t if t not in ("", None) else None))
        return out

    # ---- the panel's questions ----
    def rp_groups(self):
        a = self.app
        if self.view == 1:
            items = list(getattr(a.inst_list, "items", []) or [])
            by = {}
            for k, it in enumerate(items):
                by.setdefault(it.get("kind") or "Other", []).append((k, it))
            out = []
            for kind in sorted(by, key=str.lower):
                rows = [{"key": f"i{k}", "title": it["name"],
                         "sub": " \u00b7 ".join(b for b in (it.get("provider"), it.get("date")) if b),
                         "right": it.get("version") or "", "tick": None}
                        for k, it in sorted(by[kind], key=lambda kv: kv[1]["name"].lower())]
                out.append({"key": "k:" + kind, "name": kind, "icon": "chip", "count": f"{len(rows)}",
                            "tick": None, "rows": rows})
            return out
        if self.view != 0:
            return []
        st = a.drv_list.status
        by = {}
        for iid, u, name, detail, date, size, kind in self._upd_rows():
            by.setdefault(kind, []).append((iid, name, detail, date, size))
        out = []
        for kind in sorted(by, key=str.lower):
            rows = []
            for iid, name, detail, date, size in sorted(by[kind], key=lambda r: r[1].lower()):
                s_kind, s_text = st.get(iid, (None, ""))
                rows.append({"key": iid, "title": name, "sub": detail,
                             "right": s_text or date or size,
                             "right_col": {"ok": "good", "failed": "bad", "busy": "accent"}.get(s_kind),
                             "tick": "on" if iid in a.selected else "off"})
            k = sum(1 for r in rows if r["key"] in a.selected)
            out.append({"key": "k:" + kind, "name": kind, "icon": "chip", "count": f"{len(rows)}",
                        "tick": "on" if k == len(rows) else "part" if k else "off", "rows": rows})
        return out

    def rp_all(self):
        a = self.app
        if self.view == 0 and a.updates:
            n, k = len(a.updates), len(a.selected)
            return ("on" if k == n else "part" if k else "off"), "Select all"
        if self.view == 1:
            n = len(getattr(a.inst_list, "items", []) or [])
            return None, f"{n} driver{'s' if n != 1 else ''} installed" if n else "No scan yet"
        return None, {"new": "Not scanned yet", "scanning": "Scanning\u2026", "ok": "No driver updates",
                      "error": "Couldn't check"}.get(a._drv["state"], "No driver updates")

    def rp_selected(self):
        return self.sel

    def rp_tick(self, key):
        self.app._toggle(key)

    def rp_tick_group(self, gkey):
        a = self.app
        if a.busy:
            return
        ids = [iid for iid, _u, _n, _d, _dt, _s, kind in self._upd_rows() if "k:" + kind == gkey]
        if all(i in a.selected for i in ids):
            a.selected -= set(ids)
        else:
            a.selected |= set(ids)
        a.drv_list._draw()
        a._refresh_install_btn()

    def rp_tick_all(self):
        a = self.app
        a._set_all(len(a.selected) < len(a.updates))

    def rp_switch(self, key):
        pass

    def rp_select(self, key):
        self.sel = None if key == self.sel else key
        self.app.drv_panel.refresh()

    def rp_rescan(self):
        self.app.start_scan()

    def rp_busy(self):
        return self.app.busy

    def rp_empty(self):
        a = self.app
        if self.view == 1:
            return "Scan your drivers to list everything installed on this PC."
        return {"new": "Scan to see which drivers have updates.", "scanning": "Looking for driver updates\u2026",
                "error": "Windows Update didn't give an answer. Try again in a moment."}.get(
            a._drv["state"], "Your drivers are up to date.")

    def rp_detail(self):
        a, key = self.app, self.sel
        if not key:
            return None
        if self.view == 1:
            items = getattr(a.inst_list, "items", []) or []
            try:
                it = items[int(key[1:])]
            except (ValueError, IndexError):
                return None
            return {"icon": "chip", "title": it["name"], "sub": it.get("provider") or "",
                    "right": it.get("version") or "",
                    "kv": [("Kind of device", it.get("kind") or "-"), ("Maker", it.get("provider") or "-"),
                           ("Version", it.get("version") or "-"), ("Driver date", it.get("date") or "-")]}
        u = a.updates.get(key)
        if u is None:
            return None
        name, detail, date, size = driver_row(u)
        s_kind, s_text = a.drv_list.status.get(key, (None, ""))
        tag = ({"ok": ("Installed", "good"), "failed": (s_text or "Failed", "bad"), "busy": ("Installing", "accent")}
               .get(s_kind) or ("Update available", "good"))
        kv = [("Kind of device", driver_kind(u.get("klass")))]
        if u.get("manufacturer"):
            kv.append(("Maker", u["manufacturer"]))
        if date:
            kv.append(("Released", date))
        if size:
            kv.append(("Download size", size))
        kv.append(("Source", "Windows Update"))
        btns = []
        if not a.busy and s_kind != "ok":
            btns.append(("Install just this one", "down", lambda: self._install_one(key)))
        return {"icon": "chip", "title": name, "sub": detail, "tag": tag,
                "text": (u.get("title") or "").strip(), "kv": kv, "buttons": btns}

    def _install_one(self, key):
        a = self.app
        if a.busy:
            return
        a.selected = {key}
        a.drv_list._draw()
        a._refresh_install_btn()
        a.start_install()

    def rp_intro(self):
        a = self.app
        d = a._drv
        n = d.get("n", 0)
        head = {"updates": f"{n} driver update{'s' if n != 1 else ''} available",
                "ok": "Your drivers are up to date", "error": "Couldn't check for driver updates",
                "installing": "Installing drivers\u2026", "scanning": "Scanning\u2026"}.get(d["state"],
                                                                                         "Keep your hardware current")
        return ("chip", head, "Newer drivers fix bugs and can make your PC faster and more stable.",
                "Tick the drivers you want, then press Install. Nothing is installed unless you choose it.")

    def rp_intro_buttons(self):
        a = self.app
        if self.view != 0:
            return []
        on = bool(a.restore_var.get())
        return [(f"Restore point first: {'On' if on else 'Off'}", "shield", self._flip_restore)]

    def _flip_restore(self):
        a = self.app
        a.restore_var.set(not a.restore_var.get())
        a.drv_list._draw()
        a._drv_panel_sync()

    def rp_footer(self):
        a = self.app
        d = a._drv
        k = len(a.selected)
        ready = not a.busy
        if d["state"] == "installing":
            note = "Installing\u2026 Don't shut down the PC; the screen may flicker while drivers change."
        elif self.view == 0:
            note = ("A restore point and a copy of each replaced driver are made first, so History can "
                    "roll back." if a.restore_var.get() else
                    "No restore point, but each replaced driver is copied first so History can roll back.")
        else:
            note = f"Last scanned {dash_ago(d['at'])}." if d.get("at") else "Scan to list your drivers."
        scan = "Scan now" if d["state"] == "new" else "Try again" if d["state"] == "error" else "Scan again"
        if d["state"] == "installing":
            main = ("Installing\u2026", False)
        else:
            main = (f"Install {k} driver{'s' if k != 1 else ''}" if k else "Install", bool(ready and k))
        return (note, f"{k} selected" if (self.view == 0 and a.updates) else "", (scan, ready), main)

    def rp_secondary(self):
        self.app.start_scan()

    def rp_primary(self):
        self.app.start_install()

    def rp_tab(self, i):
        a = self.app
        self.view, self.sel = i, None
        a.drv_panel.list.top = 0.0
        a.drv_panel.set_body(a.intel_body if i == 2 else None)
        a.drv_panel.refresh()


class ResultsPanel(tk.Frame):
    """A results panel as in the mockup, in one card: ResultsHeader (title, search, tabs),
    ResultsList (left) and ResultsDetail (right), and ResultsFooter (a note, the count, an
    outline button and the main one).

    The page passes itself as `src` and answers these (rp_*):
        rp_groups() -> [{"key", "name", "icon", "count", "tick", "rows": [row]}]
            row: {"key", "title", "sub", "right", "right_col", "tick", "switch", "dim"}
            ("tick": "on" / "off" / "part", or None for no tick box; "switch": True / False / None)
        rp_all() -> (tick state or None, text);  rp_selected() -> row key or None
        rp_tick(key), rp_tick_group(gkey), rp_tick_all(), rp_switch(key), rp_select(key)
        rp_rescan(), rp_busy(), rp_empty() -> text when the list is empty
        rp_detail() -> None or {"icon", "title", "sub", "right" | "tag": (text, palette key),
                                "text", "kv": [(k, v)], "buttons": [(label, icon, command)],
                                "items": [(icon, name, amount)]}
        rp_intro() -> (icon, heading, paragraph, second paragraph)
        rp_footer() -> (note, count, (secondary label, enabled), (main label, enabled))
        rp_secondary(), rp_primary(), rp_tab(index); optional rp_menu(key, x, y)"""

    def __init__(self, parent, app, src, title, tabs, placeholder="Search", search=True, cols=None):
        """cols: the list as a table (wider, beside a narrower detail pane): [(title, key, width)]
        with the widths in px at 100 %, laid out from the right (the name gets the rest); each
        row gives its values in row["cols"][key] (a str, or ("dots", n, word) for importance)."""
        super().__init__(parent, highlightthickness=1, bd=0)
        self.app, self.src = app, src
        self.cols: "list[tuple[str, str, int]] | None" = cols
        px = app.px
        app._cards.append(self)
        self.query = ""
        self.rowconfigure(1, weight=1)
        # a table needs the room for its columns: it takes about two thirds, the intro the rest
        self.columnconfigure(0, weight=7 if cols else 5, uniform="rp")
        self.columnconfigure(2, weight=3 if cols else 7, uniform="rp")
        self.head = ResultsHeader(self, app, title, tabs, on_tab=self._tab,
                                  on_search=self._search if search else None, placeholder=placeholder)
        self.head.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(px(4), 0))
        self.list = ResultsList(self, self)
        self.list.grid(row=1, column=0, sticky="nsew")
        self.divider = tk.Frame(self, width=1, bd=0, highlightthickness=0)
        self.divider.grid(row=1, column=1, sticky="ns")
        self.detail = ResultsDetail(self, self)
        self.detail.grid(row=1, column=2, sticky="nsew")
        self.foot = ResultsFooter(self, app, src.rp_secondary, src.rp_primary)
        self.foot.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(0, px(6)))
        if getattr(app, "c", None):
            self.apply_colors(app.c)

    def _search(self, q):
        self.query = q
        self.list.top = 0.0
        self.refresh()

    def _tab(self, i):
        self.src.rp_tab(i)
        self.list.enter()

    def groups(self):
        """The page's groups, filtered by the search box (empty groups are left out)."""
        q = self.query
        out = []
        for g in self.src.rp_groups():
            rows = [r for r in g["rows"] if not q or q in (r.get("title") or "").lower()
                    or q in (r.get("sub") or "").lower()]
            if rows or not q:
                if rows or g.get("keep"):
                    out.append(dict(g, rows=rows))
        return out

    def set_tabs(self, tabs=None, active=None):
        self.head.set_tabs(tabs, active)

    def set_body(self, widget=None):
        """Show `widget` in place of the list and detail pane (None: the list and pane again)."""
        cur = getattr(self, "_body", None)
        if widget is cur:
            return
        if cur is not None:
            cur.grid_remove()
        if widget is None:
            self.list.grid()
            self.divider.grid()
            self.detail.grid()
        else:
            self.list.grid_remove()
            self.divider.grid_remove()
            self.detail.grid_remove()
            widget.grid(row=1, column=0, columnspan=3, sticky="nsew")
        self._body = widget

    def refresh(self):
        self.list.redraw()
        self.detail.redraw()
        self.foot.update_state(*self.src.rp_footer())

    def apply_colors(self, c):
        self.configure(bg=c["surface"], highlightbackground=c["border"], highlightcolor=c["border"])
        self.divider.configure(bg=blend(c["surface"], c["text"], 0.11))
        self.head.redraw()
        self.list.redraw()
        self.detail.redraw()
        self.foot.redraw()


class UpdateInfoDialog:
    """A program's update details over the dimmed app (like a web page's modal): its name,
    a box of facts (current and available version, importance, when it was last updated)
    and buttons along the bottom. Two borderless windows: a see-through black one over the
    app, and the card on it, which fade in together. Esc, the X and Close shut it.
    rows: [(label, value)] with value a str, or ("dots", n, text) for the importance dots.
    buttons: [(label, kind, command)] (kind: "primary" or "outline")."""

    DIM = 0.55

    def __init__(self, app, title, rows, buttons):
        self.app, self.title, self.rows, self.buttons = app, title, rows, buttons
        self.hot, self._hits, self._closed = None, {}, False
        px, c = app.px, app.c
        self.f_title = tkfont.Font(root=app, family=FONT, size=-px(26), weight="bold")
        self.f_k = tkfont.Font(root=app, family=FONT, size=-px(15), weight="bold")
        self.f_v = tkfont.Font(root=app, family=FONT, size=-px(15))
        self.f_btn = tkfont.Font(root=app, family=FONT, size=-px(16), weight="bold")
        ax, ay, aw, ah = app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height()
        self.dim = tk.Toplevel(app, bg="#000000")
        self.dim.withdraw()
        self.dim.overrideredirect(True)
        self.dim.transient(app)
        self.dim.geometry(f"{aw}x{ah}+{ax}+{ay}")
        self.W = min(px(720), aw - px(60))
        self.H = px(150) + len(rows) * px(48) + px(150)
        self.x, self.y = ax + (aw - self.W) // 2, ay + (ah - self.H) // 2
        self.card = tk.Toplevel(app)
        self.card.withdraw()
        self.card.overrideredirect(True)
        self.card.transient(app)
        self.cv = tk.Canvas(self.card, width=self.W, height=self.H, highlightthickness=0, bd=0, bg=c["surface"])
        self.cv.pack(fill="both", expand=True)
        self._aa_img = AAImage(self.cv)
        self.cv.bind("<Motion>", self._motion)
        self.cv.bind("<Leave>", lambda _e: self._set_hot(None))
        self.cv.bind("<Button-1>", self._click)
        self.card.bind("<Escape>", lambda _e: self.close())
        self.dim.bind("<Button-1>", lambda _e: self.close())
        # keyboard: Tab / arrows move between the buttons, Enter or Space presses the one lit
        try:
            self._back_to = app.focus_get()                   # focus returns here when it closes
        except (tk.TclError, KeyError):
            self._back_to = None
        for key, step in (("<Tab>", 1), ("<Shift-Tab>", -1), ("<Right>", 1), ("<Left>", -1),
                          ("<Down>", 1), ("<Up>", -1)):
            self.card.bind(key, lambda _e, s=step: (self._key_step(s), "break")[1])
        for key in ("<Return>", "<space>"):
            self.card.bind(key, lambda _e: (self._key_press(), "break")[1])
        for w, a in ((self.dim, 0.0), (self.card, 0.0)):
            try:
                w.attributes("-alpha", a)
            except tk.TclError:
                pass
        self.card.geometry(f"{self.W}x{self.H}+{self.x}+{self.y + px(12)}")
        self.dim.deiconify()
        self.card.deiconify()
        self._own(self.dim)
        self._own(self.card)
        self._round_corners()
        self._draw()
        self.dim.lift(app)
        self.card.lift(self.dim)
        self.card.focus_force()
        self.card.after(40, self._grab)
        self._fade(0.0, 1.0, 0.16)

    def _own(self, win):
        """Make the app window its owner, so Windows keeps it above the app (and hides it with it)."""
        try:
            u = ctypes.windll.user32
            fn = getattr(u, "SetWindowLongPtrW", None) or u.SetWindowLongW
            fn.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p]
            fn(int(win.wm_frame(), 16), -8, int(self.app.wm_frame(), 16))    # GWLP_HWNDPARENT
        except Exception:
            pass

    def _round_corners(self):
        """Windows 11 rounds the card's corners itself (the card stays one plain window)."""
        try:
            hwnd = int(self.card.wm_frame(), 16)
            pref = ctypes.c_int(2)                        # DWMWCP_ROUND
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(pref), ctypes.sizeof(pref))
            # a borderless popup isn't rounded by Windows on its own: clip it to a rounded shape
            d = self.app.px(36)
            rgn = ctypes.windll.gdi32.CreateRoundRectRgn(0, 0, self.W + 1, self.H + 1, d, d)
            if rgn:
                ctypes.windll.user32.SetWindowRgn(hwnd, rgn, True)    # (Windows owns the region now)
        except Exception:
            pass

    def _grab(self):
        try:
            self.card.grab_set()
        except tk.TclError:
            pass

    def _fade(self, a, b, dur, then=None):
        px = self.app.px
        if not windows_animations_on():
            dur = 0.0
        t0 = time.perf_counter()

        def step():
            if self._closed and b > 0:
                return
            k = 1.0 if dur <= 0 else min(1.0, (time.perf_counter() - t0) / dur)
            e = 1 - (1 - k) ** 3
            v = a + (b - a) * e
            try:
                self.dim.attributes("-alpha", self.DIM * v)
                self.card.attributes("-alpha", v)
                self.card.geometry(f"+{self.x}+{int(self.y + px(12) * (1 - v))}")
            except tk.TclError:
                return
            if k < 1:
                self.card.after(frame_delay(t0, 16), step)
            elif then:
                then()
        step()

    def close(self):
        if self._closed:
            return
        self._closed = True
        try:
            self.card.grab_release()
        except tk.TclError:
            pass

        def gone():
            for w in (self.card, self.dim):
                try:
                    w.destroy()
                except tk.TclError:
                    pass
            try:
                if self._back_to is not None and self._back_to.winfo_exists():
                    self._back_to.focus_force()           # (the app window must become active again too)
            except tk.TclError:
                pass
        self._fade(1.0, 0.0, 0.12, then=gone)

    def _hit(self, x, y):
        return next((k for k, (x0, y0, x1, y1) in self._hits.items() if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hot(self, k):
        if k != self.hot:
            self.hot = k
            self.cv.configure(cursor="hand2" if k is not None else "")
            self._draw()

    def _motion(self, e):
        self._set_hot(self._hit(e.x, e.y))

    def _key_step(self, step):
        n = len(self.buttons)
        if n:
            self._set_hot(((self.hot if isinstance(self.hot, int) else -1 if step > 0 else n) + step) % n)

    def _key_press(self):
        if isinstance(self.hot, int):
            k = self.hot
        else:
            k = next((i for i, b in enumerate(self.buttons) if b[2]), None)      # the first real action
            if k is None:
                self.close()
                return
        cmd = self.buttons[k][2]
        self.close()
        if cmd:
            self.app.after(10, cmd)

    def _click(self, e):
        k = self._hit(e.x, e.y)
        if k is None:
            return
        if k == "x":
            self.close()
            return
        cmd = self.buttons[k][2]
        self.close()
        if cmd:
            self.app.after(10, cmd)

    def _draw(self):
        cv, c, px = self.cv, self.app.c, self.app.px
        cv.delete("all")
        bg = c["surface"]
        W, H = self.W, self.H
        self._hits = {}
        with AALayer(cv, self._aa_img, bg) as p:
            # the close X, top right
            xx, xy, xr = W - px(34), px(34), px(16)
            hot = self.hot == "x"
            if hot:
                p.oval(xx - xr, xy - xr, xx + xr, xy + xr, fill=blend(bg, c["text"], 0.08))
            k = px(6.5)
            col = c["text"] if hot else blend(bg, c["text"], 0.7)
            p.line((xx - k, xy - k, xx + k, xy + k), col, max(1.5, px(1.8)), cap="round")
            p.line((xx + k, xy - k, xx - k, xy + k), col, max(1.5, px(1.8)), cap="round")
            self._hits["x"] = (xx - xr, xy - xr, xx + xr, xy + xr)
            # the name
            m = px(56)
            cv.create_text(m, px(86), anchor="w", text=fit_text(self.title, self.f_title, W - 2 * m - px(30)),
                           font=self.f_title, fill=c["text"])
            # the facts, in a box a shade lighter than the card
            by0 = px(128)
            by1 = by0 + px(28) + len(self.rows) * px(48) - px(8)
            box = blend(bg, c["text"], 0.05)
            p.rrect(m - px(1), by0 - px(1), W - m + px(1), by1 + px(1), px(10), fill=blend(bg, c["text"], 0.14))
            p.rrect(m, by0, W - m, by1, px(9), fill=box)
            kx = m + px(58)
            vx = kx + max(self.f_k.measure(lbl) for lbl, _v in self.rows) + px(56)
            for i, (lbl, val) in enumerate(self.rows):
                y = by0 + px(38) + i * px(48)
                cv.create_text(kx, y, anchor="w", text=lbl, font=self.f_k, fill=c["text"])
                if isinstance(val, tuple) and val and val[0] == "dots":
                    _t, n, text = val
                    for d in range(3):
                        r = px(5)
                        dx = vx + r + d * px(17)
                        p.oval(dx - r, y - r, dx + r, y + r,
                               fill=c["warn"] if d < n else blend(box, c["text"], 0.18))
                    cv.create_text(vx + 3 * px(17) + px(10), y, anchor="w", text=text, font=self.f_v, fill=c["text"])
                else:
                    cv.create_text(vx, y, anchor="w", text=fit_text(str(val), self.f_v, W - m - px(30) - vx),
                                   font=self.f_v, fill=c["text"])
            # the buttons, centred along the bottom
            bh, gap = px(54), px(22)
            widths = [self.f_btn.measure(lbl) + px(52) for lbl, _k, _c in self.buttons]
            x = (W - (sum(widths) + gap * (len(widths) - 1))) / 2
            yb = H - px(46) - bh / 2
            for i, ((lbl, kind, _cmd), bw) in enumerate(zip(self.buttons, widths)):
                draw_pill_button(p, x, yb - bh / 2, x + bw, yb + bh / 2, lbl, self.f_btn, cv, c, bg, kind, True,
                                 1.0 if self.hot == i else 0.0)
                self._hits[i] = (x, yb - bh / 2, x + bw, yb + bh / 2)
                x += bw + gap


def update_importance(installed, latest, status):
    """How much an update matters, from the size of the version jump: (dots 1-3, word)."""
    if status == "eol":
        return 3, "High (past end of support)"
    a, b = vkey(installed or ""), vkey(latest or "")
    if a == (0, 0, 0, 0) or b == (0, 0, 0, 0):
        return 2, "Medium"
    if b[0] > a[0]:
        return 3, "High"
    if b[1] > a[1]:
        return 2, "Medium"
    return 1, "Low"


CLEAN_GROUPS = (("System", "grid", ("temp", "wer", "dumps", "recycle")),
                ("Browsers", "globe", ("chrome_cache", "edge_cache", "chrome_cookies", "edge_cookies")))


class CleanCategoryList(EnterAnim, tk.Canvas):
    """Left column of the Cleanup results (the mockup's grouped tick list): a 'Select all'
    row with a rescan button, then the System and Browsers groups (each can fold up) with a
    row per category: tick box, icon, name, what was found and its size."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self._aa_p = None
        self.hover = None
        self.shut = set()                                 # folded groups
        self.top = 0.0                                    # scrolled this far
        self._rows = []                                   # (kind, key, y0, y1)
        self.f_b = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_n = tkfont.Font(root=self, family=FONT, size=10)
        self.f_s = tkfont.Font(root=self, family=FONT, size=8)
        self.f_sz = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)
        self.bind("<MouseWheel>", self._wheel)

    def _shown(self, tids):
        """The categories of a group that match the search box."""
        q = getattr(self.tab, "query", "")
        if not q:
            return list(tids)
        out = []
        for tid in tids:
            label = next(t["label"] for t in CLEAN_TARGETS if t["id"] == tid).lower()
            d = self.tab.data.get(tid) or {}
            if q in label or any(q in it["label"].lower() for it in d.get("items", ())):
                out.append(tid)
        return out

    def _content_h(self):
        px = self.px
        h = px(56)
        for name, _i, tids in CLEAN_GROUPS:
            shown = self._shown(tids)
            if shown:
                h += px(50) + (0 if name in self.shut else len(shown) * px(60))
        return h

    def _wheel(self, e):
        room = max(0, self._content_h() - self.winfo_height())
        self.top = max(0.0, min(room, self.top - (e.delta / 120) * self.px(56)))
        self.redraw()

    def _hit(self, y):
        for kind, key, y0, y1 in self._rows:
            if y0 <= y < y1:
                return kind, key
        return None

    def _set_hover(self, h):
        if h != self.hover:
            self.hover = h
            self.configure(cursor="hand2" if h else "")
            self.redraw()

    def _motion(self, e):
        self._set_hover(self._hit(e.y))

    def _click(self, e):
        h = self._hit(e.y)
        if h is None:
            return
        kind, key = h
        tab, px = self.tab, self.px
        if kind == "all":
            if e.x > self.winfo_width() - px(56):         # the round rescan button
                if tab.enabled and not tab.scanning:
                    tab.start_analyze()
            else:
                tab.set_all(self._state_of([t["id"] for t in CLEAN_TARGETS]) != "on")
        elif kind == "group":
            tids = next(g[2] for g in CLEAN_GROUPS if g[0] == key)
            if e.x < px(46):
                tab.set_tids(tids, self._state_of(tids) != "on")
            else:
                self.shut.symmetric_difference_update({key})
                self.top = max(0.0, min(self.top, max(0, self._content_h() - self.winfo_height())))
                self.redraw()
        elif e.x < px(84):
            tab.toggle_category(key)
        else:
            tab.select(key)

    def _state_of(self, tids):
        st = [self.tab.cat_state(t) for t in tids]
        return "on" if all(x == "on" for x in st) else "off" if all(x == "off" for x in st) else "part"

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        W, H = self.winfo_width(), self.winfo_height()
        base = blend(c["surface"], c["bg"], 0.45)        # the list's own, slightly darker ground
        self.configure(bg=base)
        if W < 50:
            return
        self.top = max(0.0, min(self.top, max(0, self._content_h() - H)))
        hair = blend(base, c["text"], 0.08)
        self._rows = []
        y = -self.top
        # Select all, and the rescan button
        rh = px(56)
        hov = self.hover == ("all", None)
        if hov:
            self.create_rectangle(0, y, W, y + rh, fill=blend(base, c["text"], 0.03), outline="")
        cy = y + rh / 2
        draw_tick_box(self, px(22), cy, px(20), self._state_of([t["id"] for t in CLEAN_TARGETS]), c, px, bg=base)
        self.create_text(px(56), cy, anchor="w", text="Select all", font=self.f_n, fill=c["soft"] if "soft" in c else c["text"])
        rx, rr = W - px(32), px(15)
        ready = tab.enabled and not tab.scanning
        self.create_oval(rx - rr, cy - rr, rx + rr, cy + rr, fill=base,
                         outline=blend(base, c["accent"], 0.55 if ready else 0.25), width=max(1.0, px(1.2)))
        draw_info_icon(self, "refresh", rx, cy, px(16), blend(base, c["accent"], 1.0 if ready else 0.4))
        self._rows.append(("all", None, y, y + rh))
        y += rh
        c0, hair0, n_in = c, hair, 0
        for name, icon, tids in CLEAN_GROUPS:
            tids = self._shown(tids)
            if not tids:
                continue
            gh = px(50)
            a, drop = self.enter_fx(n_in)                # (rising into place after a tab switch)
            n_in += 1
            c, hair = faded_palette(c0, base, a), blend(base, hair0, a)
            y_real, y = y, y + drop
            band = blend(base, c["text"], 0.075 if self.hover != ("group", name) else 0.1)
            self.create_rectangle(0, y, W, y + gh, fill=band, outline="")
            self.create_line(0, y, W, y, fill=hair, width=1)
            cy = y + gh / 2
            draw_tick_box(self, px(22), cy, px(20), self._state_of(tids), c, px, bg=band)
            draw_info_icon(self, icon, px(65), cy, px(19), c.get("side_hi", c["accent"]))
            self.create_text(px(88), cy, anchor="w", text=name, font=self.f_b, fill=c["text"])
            draw_info_icon(self, "chev_right" if name in self.shut else "chev_down", W - px(30), cy, px(18), c["text"])
            y = y_real
            self._rows.append(("group", name, y, y + gh))
            y += gh
            if name in self.shut:
                continue
            for tid in tids:
                ih = px(60)
                a, drop = self.enter_fx(n_in)
                n_in += 1
                c, hair = faded_palette(c0, base, a), blend(base, hair0, a)
                y_real, y = y, y + drop
                sel = tid == tab.sel
                fill = (blend(base, c["accent"], 0.17) if sel else
                        blend(base, c["text"], 0.065 if self.hover == ("item", tid) else 0.04))
                self.create_rectangle(0, y, W, y + ih, fill=fill, outline="")
                self.create_line(0, y, W, y, fill=hair, width=1)
                if sel:
                    self.create_rectangle(0, y, px(3), y + ih, fill=c["accent"], outline="")
                cy = y + ih / 2
                draw_tick_box(self, px(58), cy, px(20), tab.cat_state(tid), c, px, bg=fill)
                tx = px(91)
                t = next(x for x in CLEAN_TARGETS if x["id"] == tid)
                data = tab.data.get(tid)
                if data is None:
                    sub, size = ("Scanning\u2026" if tab.scanning else "Not scanned yet"), "\u2014"
                elif data.get("error"):
                    sub, size = "Couldn't read", "\u2014"
                else:
                    k = len(data["items"])
                    sub = f"{k} item{'s' if k != 1 else ''}"
                    if t.get("cookies"):
                        sub += " \u00b7 you will be logged out of websites"
                    size = fmt_clean_size(sum(it["bytes"] for it in data["items"]))
                sw = self.f_b.measure(size or "")
                room = W - px(24) - sw - px(14) - tx
                sub_t = fit_text(sub, self.f_s, room)
                self.create_text(tx, cy - px(9), anchor="w", text=t["label"], font=self.f_n, fill=c["text"])
                self.create_text(tx, cy + px(10), anchor="w", text=sub_t, font=self.f_s,
                                 fill=blend(fill, c["muted"], 0.8))
                self.create_text(W - px(22), cy, anchor="e", text=size, font=self.f_sz,
                                 fill=blend(fill, c["text"], 0.85))
                y = y_real
                self._rows.append(("item", tid, y, y + ih))
                y += ih
        c, hair = c0, hair0
        if y < H:
            self.create_line(0, y, W, y, fill=hair, width=1)
        if self._content_h() > H:                          # a slim scroll thumb when it overflows
            ch = self._content_h()
            th = max(px(30), H * H / ch)
            ty = (H - th) * (self.top / max(1, ch - H))
            self.create_line(W - px(4), ty + px(4), W - px(4), ty + th - px(4), fill=blend(base, c["text"], 0.25),
                             width=max(3, px(4)), capstyle="round")


class CleanDetailHead(tk.Canvas):
    """Top of the Cleanup detail pane: a round tinted badge with the group's icon, the
    category's name and what was found, and its size on the right."""

    def __init__(self, parent, tab):
        super().__init__(parent, height=tab.app.px(56), highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self._aa_p = None
        self.f_t = tkfont.Font(root=self, family=FONT, size=13, weight="bold")
        self.f_s = tkfont.Font(root=self, family=FONT, size=8)
        self.f_z = tkfont.Font(root=self, family=FONT, size=13, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())

    @aa_drawn
    def redraw(self):
        c, px, tab = getattr(self.tab.app, "c", None), self.px, self.tab
        self.delete("all")
        if not c:
            return
        bg = c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        tid = tab.sel
        icon = next((g[1] for g in CLEAN_GROUPS if tid in g[2]), "grid")
        r, cy = px(18), H / 2
        self.create_oval(0, cy - r, 2 * r, cy + r, fill=blend(bg, c["accent"], 0.16), outline="")
        draw_info_icon(self, icon, r, cy, px(17), c.get("side_hi", c["accent"]))
        d = tab.data.get(tid)
        size = fmt_clean_size(sum(it["bytes"] for it in d["items"])) if d and not d.get("error") else ""
        if d is None:
            sub = "Scanning\u2026" if tab.scanning else "Not scanned yet"
        elif d.get("error"):
            sub = "Couldn't read"
        else:
            k = len(d["items"])
            sub = f"{k} item{'s' if k != 1 else ''}"
        sw = self.f_z.measure(size) if size else 0
        tx = 2 * r + px(14)
        self.create_text(tx, cy - px(9), anchor="w", text=fit_text(tab._label(tid), self.f_t, W - tx - sw - px(20)),
                         font=self.f_t, fill=c["text"])
        self.create_text(tx, cy + px(12), anchor="w", text=sub, font=self.f_s, fill=c["muted"])
        if size:
            self.create_text(W, cy, anchor="e", text=size, font=self.f_z, fill=c["text"])


class CleanItemList(DragScrollbar, tk.Canvas):
    """Right column: every folder / file of the selected category with its own tick box.
    Only the visible rows are drawn, so thousands of temp folders stay fast."""

    def __init__(self, parent, tab):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.tab, self.px = tab, tab.app.px
        self.offset = 0
        self.hover = None
        self._aa_p = None
        self.font = tkfont.Font(family=FONT, size=10)
        self.f_b = tkfont.Font(family=FONT, size=9, weight="bold")
        self._sb_init()
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def row_h(self):
        return self.px(50)

    def _all(self):
        d = self.tab.data.get(self.tab.sel)
        return d["items"] if d and not d.get("error") else []

    def _items(self):
        """The rows shown: (index in the category, item), filtered by the search box."""
        q = getattr(self.tab, "query", "")
        return [(i, it) for i, it in enumerate(self._all()) if not q or q in it["label"].lower()]

    def reset(self):
        self.offset = 0
        self.hover = None
        self.redraw()

    def _wheel(self, e):
        n = len(self._items())
        rh = self.row_h()
        max_off = max(0, n * rh - self.winfo_height() + self.px(8))
        self.offset = max(0, min(max_off, self.offset - (e.delta / 120) * rh * 3))
        self.redraw()

    def _index(self, y):
        i = int((y + self.offset) // self.row_h())
        return i if 0 <= i < len(self._items()) else None

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None else "")
            self.redraw()

    def _content_h(self):
        return len(self._items()) * self.row_h() + self.px(8)

    def _motion(self, e):
        if self._sb_drag is not None:
            return
        self._set_hover(None if self._sb_set_hover(e.x) else self._index(e.y))

    def _click(self, e):
        if self._sb_press(e):
            return
        i = self._index(e.y)
        if i is not None:
            self.tab.toggle_item(self.tab.sel, self._items()[i][0])

    def _fit(self, text, width):
        if self.font.measure(text) <= width:
            return text
        lo, hi = 0, len(text)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if self.font.measure(text[:mid] + "…") <= width:
                lo = mid
            else:
                hi = mid - 1
        return text[:lo] + "…"

    @aa_drawn
    def redraw(self):
        c = getattr(self.tab.app, "c", None)
        if not c:
            return
        px, tab = self.px, self.tab
        self.delete("all")
        bg = c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        if W < 60:
            return
        items = self._items()
        d = tab.data.get(tab.sel)
        if not items:
            msg = ("Scanning\u2026" if tab.scanning and d is None else
                   "Press 'Scan' to see what can be cleaned." if d is None else
                   f"Couldn't read this: {d['error']}" if d.get("error") else
                   "Nothing matches your search." if self._all() else "Nothing to clean here.")
            self.create_text(W / 2, px(50), text=msg, fill=c["muted"], font=(FONT, 10), width=W - px(40))
            return
        rh = self.row_h()
        ticked = tab.ticked.get(tab.sel, set())
        first = max(0, int(self.offset // rh))
        last = min(len(items), int((self.offset + H) // rh) + 2)
        hair = blend(bg, c["text"], 0.06)
        size_w = px(90)
        for k in range(first, last):
            i, it = items[k]
            y0 = k * rh - self.offset
            cy = y0 + rh / 2
            if k == self.hover:
                self.create_rectangle(0, y0, W - px(12), y0 + rh, fill=blend(bg, c["text"], 0.03), outline="")
            if k:
                self.create_line(px(4), y0, W - px(16), y0, fill=hair, width=1)
            draw_tick_box(self, px(4), cy, px(18), "on" if i in ticked else "off", c, px, bg=bg)
            r = px(14)
            ix = px(40) + r
            self.create_oval(ix - r, cy - r, ix + r, cy + r, fill=blend(bg, c["accent"], 0.16), outline="")
            draw_info_icon(self, "folder", ix, cy, px(14), c.get("side_hi", c["accent"]))
            name = fit_text(it["label"], self.f_b, W - (ix + r + px(14)) - size_w - px(16))
            self.create_text(ix + r + px(14), cy, text=name, anchor="w", fill=c["text"], font=self.f_b)
            self.create_text(W - px(20), cy, text=fmt_clean_size(it["bytes"]), anchor="e",
                             fill=c["text"], font=self.f_b)
        self._sb_draw(c, W, H)                           # draggable scrollbar


def _ease_out_back(t, s=1.70158):
    """0..1 -> 0..1, overshooting a little before settling (a 'pop')."""
    t -= 1
    return 1 + (s + 1) * t ** 3 + s * t ** 2


# What a scan does, shown under each scan screen's orb beside a picture (art/intro):
# page key -> (headline, ((icon, title, text), ...)). Icons: see draw_info_icon.
SCAN_INFO = {
    "drivers": ("Keep your hardware running its best", (
        ("bolt", "Fix glitches and crashes", "Newer drivers cure flicker, dropouts and devices that misbehave."),
        ("tick", "You choose what installs", "Tick the drivers you want. Nothing is installed without you."),
        ("shield", "Easy to undo", "A restore point and a copy of each old driver come first, so you can go back."))),
    "programs": ("Keep your apps up to date", (
        ("shield", "Security fixes first", "Updates close the holes that older versions leave open."),
        ("bolt", "All in one go", "Update every program you tick with a single click."),
        ("down", "Straight from the publisher", "Windows Package Manager fetches the official installers."))),
    "python": ("Keep Python current", (
        ("eye", "Every Python on this PC", "Finds each installed version and where it lives."),
        ("down", "Compared with the latest", "Shows the newest release of each series beside yours."),
        ("tick", "Updated when you say", "Nothing changes until you choose it."))),
    "dotnet": ("Keep .NET current", (
        ("eye", "Runtimes and SDKs", "Lists every .NET runtime and SDK installed on this PC."),
        ("shield", "Security patches", "Compares them with Microsoft's latest releases."),
        ("tick", "Only what you pick", "Install just the updates you tick."))),
    "vcredist": ("Keep Visual C++ packages current", (
        ("bolt", "Needed by games and apps", "Many programs won't start without these packages."),
        ("eye", "Old builds found", "Compares yours with the latest supported versions."),
        ("tick", "Only what you pick", "Install just the updates you tick."))),
    "cleanup": ("Clear out the clutter", (
        ("bolt", "Free up storage space", "Remove temp files, browser caches and old error reports."),
        ("eye", "Scanning only reads", "Nothing is deleted until you tick it and press Clean."),
        ("clock", "Recent files are kept", "Temp files from the last 24 hours are left alone."))),
    "startup": ("Start Windows faster", (
        ("eye", "See what starts with Windows", "Every app that launches when you sign in."),
        ("bolt", "Switch off what you don't need", "Apps stay installed; they just stop starting on their own."),
        ("shield", "Spot the odd ones", "Unsigned apps and missing files are pointed out."))),
    "uninstall": ("Make room for what matters", (
        ("disk", "See what takes up space", "Every program, with its size and the day it was installed."),
        ("tick", "Remove several at once", "Tick the ones you don't need; each uninstalls in turn."),
        ("broom", "Clear what's left behind", "Leftover files and settings can be cleaned up afterwards."))),
}


def draw_info_icon(cv, kind, cx, cy, s, col):
    """Small line icon (about s across) for a SCAN_INFO row, on a canvas drawing anti-aliased."""
    w, r = max(1.2, s * 0.085), s * 0.42
    line = lambda *pts: cv.create_line(*pts, fill=col, width=w, capstyle="round", joinstyle="round")   # noqa: E731
    if kind == "bolt":
        line(cx + r * 0.25, cy - r, cx - r * 0.55, cy + r * 0.12, cx + r * 0.05, cy + r * 0.12,
             cx - r * 0.25, cy + r, cx + r * 0.55, cy - r * 0.12, cx - r * 0.05, cy - r * 0.12, cx + r * 0.25, cy - r)
    elif kind == "shield":
        line(cx, cy - r, cx + r * 0.8, cy - r * 0.62, cx + r * 0.8, cy + r * 0.05, cx + r * 0.45, cy + r * 0.68,
             cx, cy + r, cx - r * 0.45, cy + r * 0.68, cx - r * 0.8, cy + r * 0.05, cx - r * 0.8, cy - r * 0.62, cx, cy - r)
        line(cx - r * 0.32, cy, cx - r * 0.06, cy + r * 0.26, cx + r * 0.36, cy - r * 0.24)
    elif kind == "clock":
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=w)
        line(cx, cy - r * 0.5, cx, cy, cx + r * 0.38, cy + r * 0.22)
    elif kind == "down":
        line(cx, cy - r, cx, cy + r * 0.35)
        line(cx - r * 0.5, cy - r * 0.12, cx, cy + r * 0.4, cx + r * 0.5, cy - r * 0.12)
        line(cx - r * 0.8, cy + r, cx + r * 0.8, cy + r)
    elif kind == "eye":
        cv.create_arc(cx - r * 1.15, cy - r * 1.5, cx + r * 1.15, cy + r * 0.8, start=215, extent=110, style="arc",
                      outline=col, width=w)
        cv.create_arc(cx - r * 1.15, cy - r * 0.8, cx + r * 1.15, cy + r * 1.5, start=35, extent=110, style="arc",
                      outline=col, width=w)
        cv.create_oval(cx - r * 0.3, cy - r * 0.3, cx + r * 0.3, cy + r * 0.3, outline=col, width=w)
    elif kind == "grid":                                  # four tiles, one of them taller
        for x0, y0, x1, y1 in ((-1, -1, -0.12, 0.25), (0.12, -1, 1, -0.3), (0.12, -0.06, 1, 1), (-1, 0.49, -0.12, 1)):
            cv.create_polygon(cx + x0 * r, cy + y0 * r, cx + x1 * r, cy + y0 * r, cx + x1 * r, cy + y1 * r,
                              cx + x0 * r, cy + y1 * r, fill="", outline=col, width=w, joinstyle="round")
    elif kind == "globe":
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=w)
        cv.create_oval(cx - r * 0.45, cy - r, cx + r * 0.45, cy + r, outline=col, width=w)
        line(cx - r, cy, cx + r, cy)
    elif kind == "refresh":                               # two arrows chasing round a circle
        for st in (20, 200):
            cv.create_arc(cx - r, cy - r, cx + r, cy + r, start=st, extent=140, style="arc", outline=col, width=w)
        for ang, d in ((20, 1), (200, 1)):
            a = math.radians(ang)
            ex, ey = cx + r * math.cos(a), cy - r * math.sin(a)
            line(ex - r * 0.42, ey - r * 0.05 * d, ex, ey, ex + r * 0.1, ey - r * 0.42) if ang == 20 else \
                line(ex + r * 0.42, ey + r * 0.05, ex, ey, ex - r * 0.1, ey + r * 0.42)
    elif kind == "x":                                       # a cross in a circle (off)
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=w)
        line(cx - r * 0.38, cy - r * 0.38, cx + r * 0.38, cy + r * 0.38)
        line(cx + r * 0.38, cy - r * 0.38, cx - r * 0.38, cy + r * 0.38)
    elif kind == "alert":
        line(cx, cy - r, cx + r, cy + r * 0.78, cx - r, cy + r * 0.78, cx, cy - r)
        line(cx, cy - r * 0.3, cx, cy + r * 0.2)
        cv.create_oval(cx - w * 0.6, cy + r * 0.45 - w * 0.6, cx + w * 0.6, cy + r * 0.45 + w * 0.6, fill=col, outline="")
    elif kind == "apps":
        for dx in (-1, 1):
            for dy in (-1, 1):
                x0, y0 = cx + (0.12 if dx > 0 else -1) * r, cy + (0.12 if dy > 0 else -1) * r
                cv.create_polygon(x0, y0, x0 + 0.88 * r, y0, x0 + 0.88 * r, y0 + 0.88 * r, x0, y0 + 0.88 * r,
                                  fill="", outline=col, width=w, joinstyle="round")
    elif kind == "chip":
        k = r * 0.62
        cv.create_polygon(cx - k, cy - k, cx + k, cy - k, cx + k, cy + k, cx - k, cy + k, fill="", outline=col,
                          width=w, joinstyle="round")
        for t in (-0.3, 0.3):
            line(cx + t * r, cy - r, cx + t * r, cy - k)
            line(cx + t * r, cy + k, cx + t * r, cy + r)
            line(cx - r, cy + t * r, cx - k, cy + t * r)
            line(cx + k, cy + t * r, cx + r, cy + t * r)
    elif kind == "power":
        cv.create_arc(cx - r * 0.85, cy - r * 0.7, cx + r * 0.85, cy + r, start=125, extent=290, style="arc",
                      outline=col, width=w)
        line(cx, cy - r, cx, cy + r * 0.05)
    elif kind == "disk":
        cv.create_polygon(cx - r, cy - r * 0.6, cx + r, cy - r * 0.6, cx + r, cy + r * 0.6, cx - r, cy + r * 0.6,
                          fill="", outline=col, width=w, joinstyle="round")
        line(cx - r, cy + r * 0.15, cx + r, cy + r * 0.15)
        cv.create_oval(cx + r * 0.45 - w * 0.6, cy + r * 0.38 - w * 0.6, cx + r * 0.45 + w * 0.6, cy + r * 0.38 + w * 0.6,
                       fill=col, outline="")
    elif kind == "trash":
        line(cx - r, cy - r * 0.55, cx + r, cy - r * 0.55)
        line(cx - r * 0.3, cy - r * 0.55, cx - r * 0.3, cy - r * 0.9, cx + r * 0.3, cy - r * 0.9, cx + r * 0.3, cy - r * 0.55)
        line(cx - r * 0.72, cy - r * 0.55, cx - r * 0.55, cy + r, cx + r * 0.55, cy + r, cx + r * 0.72, cy - r * 0.55)
    elif kind == "box":
        line(cx - r, cy - r * 0.45, cx, cy - r, cx + r, cy - r * 0.45, cx + r, cy + r * 0.55, cx, cy + r,
             cx - r, cy + r * 0.55, cx - r, cy - r * 0.45)
        line(cx - r, cy - r * 0.45, cx, cy + r * 0.05, cx + r, cy - r * 0.45)
        line(cx, cy + r * 0.05, cx, cy + r)
    elif kind == "code":
        line(cx - r * 0.35, cy - r * 0.6, cx - r, cy, cx - r * 0.35, cy + r * 0.6)
        line(cx + r * 0.35, cy - r * 0.6, cx + r, cy, cx + r * 0.35, cy + r * 0.6)
    elif kind == "skip":                                    # skip forward: a triangle and a bar
        line(cx - r * 0.75, cy - r * 0.7, cx + r * 0.25, cy, cx - r * 0.75, cy + r * 0.7, cx - r * 0.75, cy - r * 0.7)
        line(cx + r * 0.7, cy - r * 0.7, cx + r * 0.7, cy + r * 0.7)
    elif kind == "link":                                    # open outside: a box with an arrow out
        line(cx + r * 0.1, cy - r * 0.85, cx + r * 0.85, cy - r * 0.85, cx + r * 0.85, cy - r * 0.1)
        line(cx + r * 0.85, cy - r * 0.85, cx - r * 0.05, cy + r * 0.05)
        line(cx - r * 0.2, cy - r * 0.6, cx - r * 0.85, cy - r * 0.6, cx - r * 0.85, cy + r * 0.85,
             cx + r * 0.6, cy + r * 0.85, cx + r * 0.6, cy + r * 0.2)
    elif kind == "copy":
        for d in (0, 1):
            o = r * 0.35 * d
            cv.create_polygon(cx - r * 0.85 + o, cy - r * 0.85 + o, cx + r * 0.5 + o, cy - r * 0.85 + o,
                              cx + r * 0.5 + o, cy + r * 0.5 + o, cx - r * 0.85 + o, cy + r * 0.5 + o,
                              fill="", outline=col, width=w, joinstyle="round")
    elif kind == "hide":                                    # an eye struck through
        cv.create_arc(cx - r * 1.1, cy - r * 1.4, cx + r * 1.1, cy + r * 0.75, start=215, extent=110, style="arc",
                      outline=col, width=w)
        cv.create_arc(cx - r * 1.1, cy - r * 0.75, cx + r * 1.1, cy + r * 1.4, start=35, extent=110, style="arc",
                      outline=col, width=w)
        line(cx - r * 0.8, cy + r * 0.8, cx + r * 0.8, cy - r * 0.8)
    elif kind == "folder":
        cv.create_polygon(cx - r, cy - r * 0.62, cx - r * 0.2, cy - r * 0.62, cx + r * 0.05, cy - r * 0.35,
                          cx + r, cy - r * 0.35, cx + r, cy + r * 0.72, cx - r, cy + r * 0.72,
                          fill="", outline=col, width=w, joinstyle="round")
    elif kind == "search":
        cv.create_oval(cx - r * 0.85, cy - r * 0.85, cx + r * 0.35, cy + r * 0.35, outline=col, width=w)
        line(cx + r * 0.3, cy + r * 0.3, cx + r * 0.95, cy + r * 0.95)
    elif kind == "broom":
        line(cx + r * 0.95, cy - r * 0.95, cx + r * 0.05, cy - r * 0.05)
        cv.create_polygon(cx - r * 0.25, cy - r * 0.25, cx + r * 0.35, cy + r * 0.35, cx - r * 0.1, cy + r * 0.95,
                          cx - r * 0.95, cy + r * 0.95, cx - r * 0.95, cy + r * 0.45, fill="", outline=col, width=w,
                          joinstyle="round")
        line(cx - r * 0.55, cy + r * 0.95, cx - r * 0.3, cy + r * 0.62)
    elif kind == "chev_down":
        line(cx - r * 0.5, cy - r * 0.22, cx, cy + r * 0.28, cx + r * 0.5, cy - r * 0.22)
    elif kind == "chev_right":
        line(cx - r * 0.22, cy - r * 0.5, cx + r * 0.28, cy, cx - r * 0.22, cy + r * 0.5)
    else:                                                # "tick": a tick in a circle
        cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, width=w)
        line(cx - r * 0.42, cy + r * 0.02, cx - r * 0.1, cy + r * 0.34, cx + r * 0.45, cy - r * 0.3)


def fit_text(text, font, room):
    """text shortened with an ellipsis to fit room pixels in font ('' if not even that fits)."""
    if not text or font.measure(text) <= room:
        return text
    lo, hi = 0, len(text)                     # the longest start of it that fits with the "..."
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if font.measure(text[:mid].rstrip() + "…") <= room:
            lo = mid
        else:
            hi = mid - 1
    return text[:lo].rstrip() + "…" if lo else ""


def draw_pill_button(p, x0, y0, x1, y1, label, font, cv, c, bg, kind="outline", enabled=True, hover=0.0):
    """A capsule button like the mockup's: 'primary' (purple gradient, white text) or
    'outline' (hairline edge, page text). Drawn into painter p; the label on canvas cv."""
    h, cy = y1 - y0, (y0 + y1) / 2
    r = h / 2
    a, b = x0 + r, x1 - r
    if kind == "primary":
        c0, c1 = "#6444ee", "#a383ff"
        if hover:
            c0, c1 = blend(c0, "#ffffff", 0.1 * hover), blend(c1, "#ffffff", 0.1 * hover)
        if not enabled:
            c0, c1 = blend(bg, c0, 0.4), blend(bg, c1, 0.4)
        p.line((a, cy, a + 0.01, cy), c0, h, cap="round")              # left cap
        p.line((b - 0.01, cy, b, cy), c1, h, cap="round")              # right cap
        n = 24
        for k in range(n):                                              # the gradient in between
            xa, xb = a + (b - a) * k / n, a + (b - a) * (k + 1) / n + 0.6
            p.line((xa, cy, min(b, xb), cy), blend(c0, c1, (k + 0.5) / n), h, cap="butt")
        ink = "#ffffff" if enabled else blend(bg, "#ffffff", 0.55)
    else:
        edge = blend(bg, c["text"], 0.22 + 0.18 * hover)
        fill = blend(bg, c["text"], 0.03 + 0.05 * hover)
        p.line((a, cy, b, cy), edge, h, cap="round")
        p.line((a, cy, b, cy), fill, h - 2 * max(1.0, h / 40), cap="round")
        ink = c["text"] if enabled else blend(bg, c["text"], 0.4)
    cv.create_text((x0 + x1) / 2, cy, text=label, font=font, fill=ink)


class ResultsHeader(tk.Canvas):
    """The top of a results panel (as in the mockup): its title and a round search box,
    then a row of tabs with rounded tops along a hairline; the open tab has a purple top
    edge and covers the hairline. tabs: [(label, icon, count or None)]."""

    def __init__(self, parent, app, title, tabs, on_tab=None, on_search=None, placeholder="Search"):
        super().__init__(parent, height=app.px(112), highlightthickness=0, bd=0)
        self.app, self.px = app, app.px
        self._aa_p = None
        self.title, self.tabs, self.active = title, list(tabs), 0
        self._searching = False                           # the search box is open (clicked or Ctrl+F)
        self.on_tab, self.on_search, self.placeholder = on_tab, on_search, placeholder
        self.f_title = tkfont.Font(root=self, family=FONT, size=12, weight="bold")
        self.f_tab = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.f_count = tkfont.Font(root=self, family=FONT, size=7, weight="bold")
        self.f_search = tkfont.Font(root=self, family=FONT, size=9)
        self.hot, self._tab_hits, self._pill = None, [], None
        self._slide, self._slide_job = None, None        # (from tab, start time) while sliding
        self.var = tk.StringVar(master=self)
        self.var.trace_add("write", lambda *_a: self._searched())
        self.entry = tk.Entry(self, textvariable=self.var, bd=0, highlightthickness=0, relief="flat",
                              font=self.f_search)
        self.entry.bind("<FocusIn>", lambda _e: self.redraw())
        self.entry.bind("<FocusOut>", lambda _e: (setattr(self, "_searching", False), self.redraw()))
        self.entry.bind("<Escape>", lambda _e: (self.var.set(""), self.focus_set()))
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hot(None))
        self.bind("<Button-1>", self._click)

    def _searched(self):
        if self.on_search:
            self.on_search(self.var.get().strip().lower())

    def set_tabs(self, tabs=None, active=None):
        if tabs is not None:
            self.tabs = list(tabs)
        if active is not None and active != self.active:
            self.active, self._slide = active, None
        self.redraw()

    SLIDE_S = 0.30

    def go_tab(self, step):
        """The next or previous tab (keyboard), as a click on it would."""
        if len(self.tabs) < 2:
            return
        to = (self.active + step) % len(self.tabs)
        self.slide_from(self.active, to)
        if self.on_tab:
            self.on_tab(to)

    def focus_search(self):
        if not self.on_search:
            return False
        self._searching = True
        self.redraw()
        self.update_idletasks()                           # the box is placed first, so it can take focus
        self.entry.focus_force()
        self.entry.select_range(0, "end")
        return True

    def slide_from(self, frm, to=None):
        """Open tab `to` (default: the open one), its highlight sliding over from tab `frm`."""
        if to is not None:
            self.active = to
        if frm == self.active or not windows_animations_on():
            self._slide = None
            self.redraw()
            return
        self._slide = (frm, time.perf_counter())
        if self._slide_job is None:
            self._slide_step()

    def _slide_step(self):
        self._slide_job = None
        self.redraw()
        if self._slide is not None:
            self._slide_job = self.after(frame_delay(self._slide[1], 16), self._slide_step)

    def _hit(self, x, y):
        for i, (x0, y0, x1, y1) in enumerate(self._tab_hits):
            if x0 <= x <= x1 and y0 <= y <= y1:
                return ("tab", i)
        if self._pill and self._pill[0] <= x <= self._pill[2] and self._pill[1] <= y <= self._pill[3]:
            return ("search", 0)
        return None

    def _set_hot(self, h):
        if h != self.hot:
            self.hot = h
            self.configure(cursor="xterm" if h and h[0] == "search" else "hand2" if h else "")
            self.redraw()

    def _motion(self, e):
        self._set_hot(self._hit(e.x, e.y))

    def _click(self, e):
        h = self._hit(e.x, e.y)
        if h is None:
            return
        if h[0] == "search":
            self._searching = True
            self.redraw()
            self.entry.focus_set()
        elif h[1] != self.active:
            self.slide_from(self.active, h[1])
            if self.on_tab:
                self.on_tab(h[1])

    @aa_drawn
    def redraw(self):
        c, px, p = getattr(self.app, "c", None), self.px, self._aa_p
        self.delete("all")
        if not c or p is None:
            return
        bg = c["surface"]
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        line1, line2 = blend(bg, c["text"], 0.08), blend(bg, c["text"], 0.13)
        ty = px(38)
        self.create_text(px(22), ty, anchor="w", text=self.title, font=self.f_title, fill=c["text"])
        self._pill = None
        if self.on_search:                                # the round search box
            pw, ph = min(px(240), W * 0.36), px(36)
            x1 = W - px(22)
            x0 = x1 - pw
            focused = self.focus_get() is self.entry
            edge = blend(bg, c["accent"], 0.75) if focused else blend(bg, c["text"], 0.17 if self.hot == ("search", 0) else 0.13)
            p.line((x0 + ph / 2, ty, x1 - ph / 2, ty), edge, ph, cap="round")
            p.line((x0 + ph / 2, ty, x1 - ph / 2, ty), bg, ph - 2 * max(1.0, px(1)), cap="round")
            draw_info_icon(self, "search", x0 + px(21), ty, px(14), blend(bg, c["text"], 0.45))
            if focused or self.var.get() or self._searching:
                self.entry.configure(bg=bg, fg=c["text"], insertbackground=c["text"])
                self.create_window(x0 + px(36), ty, anchor="w", window=self.entry, width=int(pw - px(52)),
                                   height=px(22))
            else:
                self.create_text(x0 + px(36), ty, anchor="w", text=self.placeholder, font=self.f_search,
                                 fill=blend(bg, c["text"], 0.42))
            self._pill = (x0, ty - ph / 2, x1, ty + ph / 2)
        # the tabs, along a hairline; the open one covers it (and slides across when another
        # is clicked, the labels' colours following it)
        top, r = H - px(44), px(12)
        self.create_line(0, H - 1, W, H - 1, fill=line2, width=1)
        x = px(22)
        geo = []
        for label, icon, count in self.tabs:
            cw = (self.f_count.measure(str(count)) + px(14)) if count is not None else 0
            w = px(18) + px(17) + px(9) + self.f_tab.measure(label) + (px(9) + cw if cw else 0) + px(18)
            geo.append((x, w, cw))
            x += w + px(6)
        frm, e = None, 1.0
        if self._slide is not None:
            frm, t0 = self._slide
            k = (time.perf_counter() - t0) / self.SLIDE_S
            if k >= 1 or not (0 <= frm < len(geo)):
                self._slide, frm = None, None
            else:
                e = 1 - (1 - k) ** 3                      # ease out
        self._tab_hits = []
        for i, (x, w, _cw) in enumerate(geo):             # every tab's own outline
            hov = self.hot == ("tab", i)
            p.rrect(x, top, x + w, H + r, r, fill=line1)
            p.rrect(x + 1, top + 1, x + w - 1, H + r, r - 1, fill=blend(bg, c["text"], 0.035 if hov else 0.015))
        if 0 <= self.active < len(geo):                   # the open tab's highlight
            ax, aw, _c = geo[self.active]
            if frm is not None:
                fx, fw, _c = geo[frm]
                ax, aw = fx + (ax - fx) * e, fw + (aw - fw) * e
            p.rrect(ax, top, ax + aw, H + r, r, fill=line2)
            p.rrect(ax + 1, top + 1, ax + aw - 1, H + r, r - 1, fill=c["accent"])
            p.rrect(ax + 1, top + 1 + px(2), ax + aw - 1, H + r, r - 1, fill=blend(bg, c["bg"], 0.2))
        for i, ((label, icon, count), (x, w, cw)) in enumerate(zip(self.tabs, geo)):
            lit = (e if i == self.active else (1 - e) if i == frm else 0.0)
            cy = top + (H - top) / 2 + px(1)
            ix = x + px(18) + px(17) / 2
            draw_info_icon(self, icon, ix, cy, px(17), c.get("side_hi", c["accent"]))
            lx = ix + px(17) / 2 + px(9)
            self.create_text(lx, cy, anchor="w", text=label, font=self.f_tab, fill=blend(c["muted"], c["text"], lit))
            if cw:
                cx0 = lx + self.f_tab.measure(label) + px(9)
                ch = px(18)
                p.line((cx0 + ch / 2, cy, cx0 + cw - ch / 2, cy), blend(bg, c["text"], 0.08), ch, cap="round")
                self.create_text(cx0 + cw / 2, cy, text=str(count), font=self.f_count, fill=c["muted"])
            self._tab_hits.append((x, top, x + w, H))


class ResultsFooter(tk.Canvas):
    """The strip along the bottom of a results panel (as in the mockup): a short note on the
    left, then the count of what is chosen, an outline button and the main (purple) button."""

    def __init__(self, parent, app, secondary, primary):
        super().__init__(parent, height=app.px(66), highlightthickness=0, bd=0)
        self.app, self.px = app, app.px
        self._aa_p = None
        self.cmds = {"sec": secondary, "pri": primary}
        self.state = {"note": "", "count": "", "sec": ("", False), "pri": ("", False)}
        self.hot, self._hits = None, {}
        self.f_note = tkfont.Font(root=self, family=FONT, size=9)
        self.f_count = tkfont.Font(root=self, family=FONT, size=11, weight="bold")
        self.f_btn = tkfont.Font(root=self, family=FONT, size=10, weight="bold")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hot(None))
        self.bind("<Button-1>", self._click)

    def update_state(self, note, count, sec, pri):
        """sec, pri: (label, enabled)."""
        new = {"note": note, "count": count, "sec": tuple(sec), "pri": tuple(pri)}
        if new != self.state:
            self.state = new
            self.redraw()

    def _hit(self, x, y):
        return next((k for k, (x0, y0, x1, y1) in self._hits.items() if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hot(self, k):
        if k != self.hot:
            self.hot = k
            self.configure(cursor="hand2" if k else "")
            self.redraw()

    def _motion(self, e):
        k = self._hit(e.x, e.y)
        self._set_hot(k if k and self.state[k][1] else None)

    def _click(self, e):
        k = self._hit(e.x, e.y)
        if k and self.state[k][1]:
            self.cmds[k]()

    @aa_drawn
    def redraw(self):
        c, px, p = getattr(self.app, "c", None), self.px, self._aa_p
        self.delete("all")
        if not c or p is None:
            return
        bg = c["surface"]                               # (the card's own, so its rounded corners match)
        self.configure(bg=bg)
        W, H = self.winfo_width(), self.winfo_height()
        self.create_line(0, 0, W, 0, fill=blend(c["surface"], c["text"], 0.11), width=1)
        bh, cy = px(42), H / 2
        x = W - px(22)
        self._hits = {}
        for key, kind in (("pri", "primary"), ("sec", "outline")):
            label, on = self.state[key]
            if not label:
                continue
            bw = self.f_btn.measure(label) + px(48)
            draw_pill_button(p, x - bw, cy - bh / 2, x, cy + bh / 2, label, self.f_btn, self, c, bg, kind, on,
                             1.0 if self.hot == key else 0.0)
            self._hits[key] = (x - bw, cy - bh / 2, x, cy + bh / 2)
            x -= bw + px(14)
        if self.state["count"]:
            self.create_text(x - px(6), cy, anchor="e", text=self.state["count"], font=self.f_count, fill=c["text"])
            x -= self.f_count.measure(self.state["count"]) + px(24)
        note = self.state["note"]
        room = x - px(22)
        note = fit_text(note, self.f_note, room)
        self.create_text(px(22), cy, anchor="w", text=note, font=self.f_note, fill=c["muted"])


class ScanOrb(tk.Canvas):
    """A page's start screen and scan animation, laid over its results.
      idle:   a big glowing button that breathes, with dots orbiting it, and the scan's
              steps below (as tick boxes when the page lets you choose them)
      scan:   a ring fills with the real progress while the percentage counts up, a comet
              circles the ring, ripples spread out, the step being worked on is named, each
              step below gets a spinner and then its result, and Abort Scan is offered
      finish: the ring completes and the result pops up
      then the whole screen lifts away to the results underneath (and drops back down for
      the next scan). Plain canvas shapes (no pixel effects), so it stays light. With Windows
      animations off it shows each stage without motion.
    A page plugs in through the hook methods below (CleanerScanOrb, DriverScanOrb)."""

    FRAME_MS = 16                  # ~60 fps (paced on a fixed timeline, see frame_delay)
    MIN_SCAN_S = 2.6               # the scan animation never ends sooner than this
    FINISH_S = 1.6                 # how long the result shows before the screen lifts
    START_LABEL = "SCAN"
    INFO_KEY: "str | None" = None  # this page's key in SCAN_INFO (what a scan does, shown under the orb)

    def info_key(self):
        return self.INFO_KEY
    GLOW, OUTER, INNER, RIM, RING = "#8b5cf6", "#4c1fc0", "#a57cff", "#c4b0ff", "#9d6bff"   # the sidebar's purple

    # ---- what a page plugs in ------------------------------------------------------
    def steps(self):
        """[(key, label)] in the order the scan works through them."""
        return []

    def step_result(self, key):
        """None while a step hasn't finished, else (text, colour kind or None)."""
        return None

    def step_tick(self, key):
        """True/False for a tick box the user can change before scanning; None for none."""
        return None

    def toggle_step(self, key):
        pass

    def busy_here(self):
        """Is this page's own scan (still) running?"""
        return False

    def page_enabled(self):
        return True

    def start(self):
        pass

    def request_abort(self):
        pass

    def step_tau(self, i):
        """Seconds that step i usually takes, for how fast the ring creeps inside it."""
        return 1.2

    def idle_hint(self):
        return ""

    def scan_hint(self, revealed):
        return ""

    def finish_lines(self, total, failed):
        """(big text, small text) shown in the orb when the scan has finished."""
        return str(total), ""

    def finish_hint(self, total, failed):
        return "Here's what was found"

    def draw_idle_center(self, cx, cy, rr, ready):
        c = self.app.c
        self.create_text(cx, cy, text=self.START_LABEL, font=self._font("big", rr * 0.30),
                         fill=c["text"] if ready else c["muted"])

    # ---- setup -----------------------------------------------------------------------
    def __init__(self, host, app):
        super().__init__(host, highlightthickness=0, bd=0)
        self.host, self.app, self.px = host, app, app.px
        self.mode = "idle"                       # idle, scan, finish, hidden
        self.t0 = self._last = time.perf_counter()
        self.t = 0.0
        self.disp, self.scan_t0, self.done_t, self.done_n = 0.0, 0.0, 0.0, 0
        self.ripples, self.last_ripple = [], 0.0
        self.hov, self.hover = 0.0, False
        self.spin = 0.0                          # (kept still: only the dots move when pointed at)
        self.dot_a = 0.0                         # how far the orbiting dots have travelled
        self.final, self.fin_t, self.note = None, 0.0, ""
        self._job = self._move = None
        self._circle, self._hits = (0, 0, 0), []
        self._abort, self.abort_hover = None, False      # Abort Scan button box, hovered?
        self._fonts, self._sizes = {}, {}
        self.f_small = tkfont.Font(root=self, family=FONT, size=10)
        self.f_chip = tkfont.Font(root=self, family=HEAD, size=9, weight="bold")
        self.f_size = tkfont.Font(root=self, family=FONT, size=9)
        # anti-aliased art, painted in three pictures so a still part isn't repainted with a
        # moving one: the orb (always moving), the step chips, the Abort Scan button
        self._aa_orb, self._aa_chips, self._aa_abort = AAImage(self), AAImage(self), AAImage(self)
        self._p_now = None                       # the orb's painter while it is being drawn
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)

    def _on_leave(self, _e):
        if self.abort_hover:
            self.abort_hover = False
            self._draw()
        self._set_hover(False)

    # ---- fonts sized in pixels, following the orb's size --------------------------
    def _font(self, key, size_px, bold=True):
        f = self._fonts.get(key)
        if f is None:
            f = self._fonts[key] = tkfont.Font(root=self, family=HEAD, size=-20,
                                               weight="bold" if bold else "normal")
        s = -max(8, int(size_px))
        if self._sizes.get(key) != s:
            f.configure(size=s)
            self._sizes[key] = s
        return f

    # ---- states ------------------------------------------------------------------
    def begin_scan(self, note=""):
        now = time.perf_counter()
        self.mode, self.final, self.note = "scan", None, note
        self.disp, self.scan_t0, self.done_t, self.done_n = 0.0, now, now, 0
        self.ripples, self.last_ripple = [], 0.0
        self.drop()
        self.kick()

    def finish(self, total, failed):
        """The scan is done (the animation catches up, then shows the result)."""
        self.final = (total, failed)
        self.kick()

    def abort(self, note="Scan aborted"):
        """The scan was aborted: back to the start button, saying so."""
        self.mode, self.final, self.note = "idle", None, note
        self.disp, self.ripples, self.abort_hover = 0.0, [], False
        self.configure(cursor="")
        self._draw()
        self.kick()

    def kick(self):
        if self._job is None:
            self._job = self.after(self.FRAME_MS, self._tick)

    def _can_scan(self):
        return self.mode == "idle" and self.page_enabled() and not self.app.busy and not self.busy_here()

    def _revealed(self):
        """How many steps the screen shows as done: while scanning it follows the ring
        (never ahead of the real scan), so the checklist fills in as the ring does."""
        n = len(self.steps())
        return min(n, int(self.disp * n + 1e-6)) if self.mode == "scan" else n

    # ---- covering / revealing the results --------------------------------------------
    def on_cover(self, covered):
        """Called when this screen comes down over the results (True) or lifts off them."""

    def _fade(self):
        f = getattr(self.app, "_orb_fade", None)
        return f if isinstance(f, CoverFade) else None

    def drop(self):
        """Bring the screen down over the results: the results fade away over it."""
        self.on_cover(True)
        if self.winfo_manager():
            self.place_configure(y=0)
            tk.Misc.lift(self)
            return
        f = self._fade()
        covered = f is not None and f.cover(self.host)
        self.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Misc.lift(self)
        if covered and f is not None:
            f.reveal(-1, 0.30, 18)

    def lift_away(self):
        """Lift the screen off, revealing the results underneath: it glides up and fades."""
        self.mode = "hidden"
        self.on_cover(False)
        f = self._fade()
        if f is not None and f.cover(self):
            self.place_forget()
            f.reveal(1, 0.34, 34)
        else:
            self._slide(0.0, -1.0, 0.55, then=self.place_forget)

    def _slide(self, y_from, y_to, dur, then=None):
        if self._move is not None:
            self.after_cancel(self._move)
            self._move = None
        if not windows_animations_on() or not self.winfo_viewable():
            self.place_configure(y=int(y_to * self.host.winfo_height()))
            if then:
                then()
            return
        t0 = time.perf_counter()

        def step():
            k = min(1.0, (time.perf_counter() - t0) / dur)
            e = 4 * k ** 3 if k < 0.5 else 1 - (-2 * k + 2) ** 3 / 2     # ease in and out
            self.place_configure(y=int((y_from + (y_to - y_from) * e) * self.host.winfo_height()))
            if k < 1:
                self._move = self.after(frame_delay(t0, 16), step)
            else:
                self._move = None
                if then:
                    then()
        step()

    # ---- animation clock -------------------------------------------------------------
    def _tick(self):
        self._job = None
        now = time.perf_counter()
        dt, self._last = min(0.1, now - self._last), now
        self.t = now - self.t0
        anim = windows_animations_on()
        want = 1.0 if (self.hover and self._can_scan()) else 0.0
        self.hov = want if not anim else self.hov + (want - self.hov) * min(1.0, dt * 12)
        if anim:                                 # the dots: still at rest, orbiting when pointed at
            self.dot_a += dt * (1.9 if self.mode in ("scan", "finish") else 0.75 * self.hov)
        if self.mode == "scan":
            self._advance(now, dt, anim)
        elif self.mode == "finish" and now - self.fin_t >= (self.FINISH_S if anim else 0.9):
            self.lift_away()
        visible = self.winfo_viewable()
        if visible:
            self._draw()
        if self.mode in ("scan", "finish"):
            self._job = self.after(frame_delay(self.t0, self.FRAME_MS) if visible else 200, self._tick)
        elif self.mode == "idle" and (anim or self.busy_here()):
            self._job = self.after(frame_delay(self.t0, self.FRAME_MS) if visible else 500, self._tick)

    def _advance(self, now, dt, anim):
        """Move the shown percentage towards the real progress (never faster than
        MIN_SCAN_S overall; inside a slow step it creeps on, so it never looks stuck)."""
        steps = self.steps()
        n = max(1, len(steps))
        done = sum(1 for key, _l in steps if self.step_result(key) is not None)
        if done != self.done_n:
            self.done_n, self.done_t = done, now
        finished = self.final is not None
        creep = (0.0 if finished or done >= n else
                 0.85 * (1 - math.exp(-(now - self.done_t) / self.step_tau(done))))
        real = 1.0 if finished else (done + creep) / n
        cap = (now - self.scan_t0) / self.MIN_SCAN_S if anim else 1.0
        target = min(1.0, real, cap)
        self.disp += (target - self.disp) * (min(1.0, dt * 6) if anim else 1.0)
        if target >= 1.0 and self.disp > 0.996:
            self.disp = 1.0
        if anim and now - self.last_ripple > 1.1:
            self.ripples.append(now)
            self.last_ripple = now
        self.ripples = [r for r in self.ripples if now - r < 1.8]
        if finished and self.disp >= 1.0:
            self.mode, self.fin_t = "finish", now

    # ---- drawing ---------------------------------------------------------------------
    def _layout(self, w, h):
        px = self.px
        n = max(1, len(self.steps()))
        if w <= px(700):
            cols = min(n, 2)
        elif n == 5:                                      # one row when wide, else 3 + 2 (never 4 + 1)
            cols = 5 if w > px(1000) else 3
        else:
            cols = min(n, 4)
        rows = math.ceil(n / cols)
        chip_h, gap = px(42), px(10)
        chips_h = rows * chip_h + (rows - 1) * gap
        # With room for it, the notes on what a scan does (and their picture) sit between the
        # orb and the step chips, and the orb is a little smaller. A short or narrow window
        # keeps the plain layout.
        self._info = None
        if self.info_key() in SCAN_INFO and w >= px(640):
            info_h = px(172)
            r = min(px(104), w * 0.13, (h - chips_h - info_h - px(92)) / 2.84)
            if r >= px(54):
                reach = r * 1.42
                total = 2 * reach + px(22) + px(34) + info_h + px(14) + chips_h
                cy = max(px(4), (h - total) / 2) + reach
                hint_y = cy + reach + px(22)
                self._info = (hint_y + px(34), info_h)
                return r, cy, hint_y, hint_y + px(34) + info_h + px(14), cols, chip_h, gap, hint_y + px(74)
        r = max(px(56), min(px(150), w * 0.16, (h - chips_h - px(166)) / 3.0))
        reach = r * 1.42                                  # glow and orbit reach this far
        total = 2 * reach + px(30) + px(24) + px(72) + chips_h    # room for Abort Scan too
        cy = max(px(8), (h - total) / 2) + reach
        hint_y = cy + reach + px(30)
        return r, cy, hint_y, hint_y + px(96), cols, chip_h, gap, hint_y + px(46)

    def _draw(self):
        self.delete("all")
        self._hits = []
        c = getattr(self.app, "c", None)
        w, h = self.winfo_width(), self.winfo_height()
        if not c or w < 80 or h < 80:
            return
        px, bg = self.px, c["bg"]
        self.configure(bg=bg)
        anim = windows_animations_on()
        r, cy, hint_y, chips_y, cols, chip_h, gap, btn_y = self._layout(w, h)
        cx = w / 2
        now = time.perf_counter()
        busy = self.mode in ("scan", "finish")
        breathe = 0.5 + 0.5 * math.sin(self.t * 1.8) if anim else 0.5
        rr = r                                           # (it doesn't swell or breathe)
        with AALayer(self, self._aa_orb, bg) as p:      # the orb's art, anti-aliased
            self._p_now = p
            try:
                hint = self._draw_orb(c, px, bg, cx, cy, rr, now, busy, breathe, anim)
            finally:
                self._p_now = None
        self.create_text(cx, hint_y, text=hint, font=self.f_small, fill=c["muted"],
                         width=max(px(200), w - px(80)), justify="center")
        self._abort = None
        if self.mode == "scan":                          # Abort Scan, only while scanning
            label = "Abort Scan"
            bw, bh = self.f_chip.measure(label) + px(44), px(36)
            x0, y0 = cx - bw / 2, btn_y - bh / 2
            hot = self.abort_hover
            with AALayer(self, self._aa_abort, bg):
                round_rect(self, x0, y0, x0 + bw, y0 + bh, bh / 2,
                           fill=blend(bg, c["bad"], 0.16 if hot else 0.07),
                           outline=blend(bg, c["bad"], 0.85 if hot else 0.55), width=max(1, px(1.5)))
            self.create_text(cx, btn_y, text=label, font=self.f_chip, fill=c["bad"] if hot else c["text"])
            self._abort = (x0, y0, x0 + bw, y0 + bh)
        with AALayer(self, self._aa_chips, bg):
            self._chips(c, w, chips_y, cols, chip_h, gap)
        if self._info and self.mode == "idle":           # (while it works, Abort Scan has this room)
            self._draw_info(c, w, *self._info)

    def _draw_info(self, c, w, y0, hh):
        """What a scan does: a headline and three short notes on the left, a picture on the right."""
        px, bg = self.px, c["bg"]
        head, rows = SCAN_INFO[self.info_key() or ""]
        pw = min(w - px(48), px(880))
        x0 = (w - pw) / 2
        art = hh
        f_h, f_t, f_s = self._font("info_h", px(17)), self._font("info_t", px(13)), self._font("info_s", px(12), bold=False)
        tx = x0 + px(46)
        room = pw - art - px(24) - px(46)
        self.create_text(x0, y0 + px(12), anchor="w", text=head, font=f_h, fill=c["text"])
        img = self.__dict__.get("_aa_info")
        if img is None:
            img = self._aa_info = AAImage(self)
        with AALayer(self, img, bg) as p:
            for k, (icon, title, text) in enumerate(rows):
                y = y0 + px(52) + k * px(44)
                draw_info_icon(self, icon, x0 + px(15), y + px(2), px(24), c["accent"])
                text = fit_text(text, f_s, room)                    # one line each: trim to fit
                self.create_text(tx, y - px(8), anchor="w", text=title, font=f_t, fill=c["text"])
                self.create_text(tx, y + px(11), anchor="w", text=text, font=f_s, fill=c["muted"])
            p.sprite(("intro_" + (self.info_key() or ""), "art"), x0 + pw - art, y0, art)

    def _draw_orb(self, c, px, bg, cx, cy, rr, now, busy, breathe, anim):
        """The orb, its glow, rings and words (inside an AALayer); returns the hint below it."""
        p = self._p_now
        for start in self.ripples if self.mode == "scan" else ():   # ripples spread while scanning
            age = (now - start) / 1.8
            if not 0 <= age < 1:                        # finished (or not started) by now
                continue
            rad = rr * (1.08 + 0.55 * age)
            self.create_oval(cx - rad, cy - rad, cx + rad, cy + rad,
                             outline=blend(bg, self.RIM, 0.55 * (1 - age)), width=max(1, px(2)))

        # dots orbiting (still at rest; they travel when the orb is pointed at, and while it works)
        for k in range(3):
            ang = self.dot_a * (1 + 0.35 * k) + k * 2.1
            R = rr * (1.30 + 0.05 * k)
            d = px(2.5) + k * px(0.8)
            ox, oy = cx + R * math.cos(ang), cy + R * math.sin(ang)
            self.create_oval(ox - d, oy - d, ox + d, oy + d, fill=blend(bg, "#a9c1ff", 0.75), outline="")

        # the dial: tick marks round the orb. While it works they light up with the progress;
        # at rest a faint glint drifts slowly round them (the only motion it makes on its own).
        n = self.TICKS
        r0, r1, tw = rr * 1.165, rr * 1.225, max(1.0, px(1.6))
        dim = blend(bg, c["text"], 0.13)
        if busy:
            lit_n = self.disp * n
            for k in range(n):
                a = math.radians(90 - 360.0 * k / n)
                ca, sa = math.cos(a), math.sin(a)
                f = max(0.0, min(1.0, lit_n - k))             # the tick being reached lights up gradually
                grow = 1 + 0.35 * f * (1 - min(1.0, max(0.0, lit_n - k - 1) / 4))   # the newest few stand taller
                p.line((cx + r0 * ca, cy - r0 * sa, cx + (r0 + (r1 - r0) * grow) * ca, cy - (r0 + (r1 - r0) * grow) * sa),
                       blend(dim, self.RING, f), tw, cap="round")
            ext = 359.9 * self.disp
            R1, wd = rr * 1.10, max(2, px(3))
            if ext > 0.5:
                self.create_arc(cx - R1, cy - R1, cx + R1, cy + R1, start=90, extent=-ext, style="arc",
                                outline=self.RING, width=wd)
            ang = math.radians(90 - ext)
            hx, hy, hd = cx + R1 * math.cos(ang), cy - R1 * math.sin(ang), wd * 1.1
            self.create_oval(hx - hd, hy - hd, hx + hd, hy + hd, fill="#dbe6ff", outline="")
        else:
            glint = (self.t / 9.0 if anim else 0.0) % 1.0 * n     # one slow lap every 9 seconds
            base = blend(bg, c["text"], 0.13 + 0.05 * self.hov)
            for k in range(n):
                a = math.radians(90 - 360.0 * k / n)
                ca, sa = math.cos(a), math.sin(a)
                d = min(abs(k - glint), n - abs(k - glint))     # ticks from the glint, round the dial
                f = 0.30 * math.exp(-(d / 4.0) ** 2) if anim else 0.0
                p.line((cx + r0 * ca, cy - r0 * sa, cx + r1 * ca, cy - r1 * sa), blend(base, self.RING, f), tw,
                       cap="round")

        # No solid orb: rings over the plain page. At rest the three rings lie on top of each
        # other as one circle; when a scan starts they open out and turn like a gyroscope.
        self._circle = (cx, cy, rr)
        ink, soft = c["text"], c["muted"]
        if self.mode == "scan":
            open_k = min(1.0, (now - self.scan_t0) / 0.9) if anim else 1.0
            self._gyro(p, cx, cy, rr, (now - self.scan_t0) if anim else 0.0, px, bg, c["accent"],
                       1 - (1 - open_k) ** 3)
        elif self.mode == "idle":
            self._gyro(p, cx, cy, rr, 0.0, px, bg, blend(c["accent"], c["text"], 0.2 * self.hov), 0.0)

        # words inside and under the orb
        rev = self._revealed()
        step_list = self.steps()
        if self.mode == "idle":
            self.draw_idle_center(cx, cy, rr, self._can_scan())
            if self.busy_here():
                hint = f"Stopping the scan... {self.START_LABEL} is ready in a moment."
            elif self.app.busy and not self._can_scan():
                hint = f"Another task is running. {self.START_LABEL} is ready when it finishes."
            elif self.note:                                # e.g. "Scan aborted"
                hint = f"{self.note}. Press {self.START_LABEL} to start again."
            else:
                hint = self.idle_hint()
        elif self.mode == "scan":
            self.create_text(cx, cy - rr * 0.06, text=f"{int(self.disp * 100)}%",
                             font=self._font("big", rr * 0.34), fill=ink)
            label = step_list[rev][1] if rev < len(step_list) else "Finishing up"
            self.create_text(cx, cy + rr * 0.32, text=label, font=self._font("small", rr * 0.09, bold=False),
                             fill=soft)
            hint = self.scan_hint(rev) + (f"  ·  {self.note}" if self.note else "")
        else:                                              # finish: the result pops up
            total, failed = self.final or (0, False)
            s = _ease_out_back(min(1.0, (now - self.fin_t) / 0.4)) if anim else 1.0
            big, small = self.finish_lines(total, failed)
            if small:
                self.create_text(cx, cy - rr * 0.08, text=big,
                                 font=self._font("big", max(1, rr * 0.27 * s)), fill=ink)
                self.create_text(cx, cy + rr * 0.24, text=small,
                                 font=self._font("small", max(1, rr * 0.10 * s), bold=False), fill=soft)
            else:
                self.create_text(cx, cy, text=big, font=self._font("big", max(1, rr * 0.22 * s)),
                                 fill=ink)
            hint = self.finish_hint(total, failed)
        return hint

    TICKS = 72                     # tick marks round the orb while it works

    def _gyro(self, p, cx, cy, rr, t, px, bg, ink, open_k=1.0):
        """Three thin rings turning inside the orb while it scans, like a gyroscope: each is
        a circle seen at a slant, so it shows as an ellipse that turns round the middle
        while it tips towards and away from you (its short side breathes).
        open_k 0: the three lie flat on each other as one circle (at rest); 1: full motion."""
        a = rr * 0.92
        for k, (spin, tip, phase) in enumerate(((0.62, 0.90, 0.0), (-0.47, 0.70, 2.1), (0.36, 1.15, 4.2))):
            moving = a * (0.34 + 0.52 * abs(math.sin(t * tip + phase)))  # how open the ring looks
            b = a + (moving - a) * open_k
            rot = t * spin + phase
            cr, sr = math.cos(rot), math.sin(rot)
            pts = []
            for j in range(49):
                u = 2 * math.pi * j / 48
                x, y = a * math.cos(u), b * math.sin(u)
                pts += [cx + x * cr - y * sr, cy + x * sr + y * cr]
            p.line(pts, blend(bg, ink, 0.95 - 0.2 * k * open_k), max(1.0, px(1.6)), cap="round")

    def _chips(self, c, w, y0, cols, chip_h, gap):
        """The steps as tick boxes or status marks (idle), or as a checklist filling in."""
        px, bg = self.px, c["bg"]
        steps = self.steps()
        cw = min(px(250), (w - px(60) - (cols - 1) * gap) / cols)
        x0 = (w - (cols * cw + (cols - 1) * gap)) / 2
        rev = self._revealed()
        last_row, n = (len(steps) - 1) // cols, len(steps)
        for k, (key, text) in enumerate(steps):
            short = cols - (n - last_row * cols) if k // cols == last_row else 0   # a short last row sits centred
            x = x0 + short * (cw + gap) / 2 + (k % cols) * (cw + gap)
            y = y0 + (k // cols) * (chip_h + gap)
            cy = y + chip_h / 2
            round_rect(self, x, y, x + cw, y + chip_h, px(10), fill=blend(bg, c["text"], 0.05), outline="")
            res = self.step_result(key) if k < rev else None
            pending = self.mode == "scan" and k >= rev
            current = self.mode == "scan" and k == rev
            tick = self.step_tick(key)
            if tick is not None:
                draw_tick_box(self, x + px(12), cy, px(18), "on" if tick else "off", c, px)
            else:                                     # a status mark: waiting / done / problem
                mx, mr = x + px(21), px(8)
                if res is None:
                    self.create_oval(mx - mr, cy - mr, mx + mr, cy + mr, outline=blend(bg, c["muted"], 0.6),
                                     width=max(1, px(1.5)))
                else:
                    col = c["bad"] if res[1] == "bad" else c["good"]
                    self.create_oval(mx - mr, cy - mr, mx + mr, cy + mr, fill=col, outline=col)
                    if res[1] == "bad":
                        self.create_line(mx, cy - px(4), mx, cy + px(1), fill="#ffffff", width=max(2, px(2)))
                        self.create_oval(mx - px(1), cy + px(3), mx + px(1), cy + px(5), fill="#ffffff",
                                         outline="#ffffff")
                    else:
                        self.create_line(mx - px(4), cy, mx - px(1), cy + px(3), mx + px(4), cy - px(3),
                                         fill="#ffffff", width=max(2, px(2)), capstyle="round",
                                         joinstyle="round")
            right = x + cw - px(12)
            if current:                                                    # worked on now
                sr = px(6)
                self.create_arc(right - 2 * sr, cy - sr, right, cy + sr, start=-self.t * 400, extent=270,
                                style="arc", outline=c["accent"], width=max(2, px(2)))
                right -= 2 * sr + px(8)
            elif res is not None:                                          # done: its result
                col = c.get(res[1], c["muted"]) if res[1] else c["muted"]
                self.create_text(right, cy, text=res[0], anchor="e", font=self.f_size, fill=col)
                right -= self.f_size.measure(res[0]) + px(8)
            lx = x + px(42)
            label = DriverList._fit(text, self.f_chip, right - lx)
            self.create_text(lx, cy, text=label, anchor="w", font=self.f_chip,
                             fill=blend(bg, c["text"], 0.45) if pending and not current else c["text"])
            if self.mode == "idle" and tick is not None:
                self._hits.append((x, y, x + cw, y + chip_h, key))

    # ---- input ------------------------------------------------------------------------
    def _in_orb(self, x, y):
        cx, cy, rr = self._circle
        return rr > 0 and (x - cx) ** 2 + (y - cy) ** 2 <= rr * rr

    def _set_hover(self, on):
        if on != self.hover:
            self.hover = on
            self.kick() if windows_animations_on() else self._draw()

    def _in_abort(self, x, y):
        b = self._abort if self.mode == "scan" else None
        return b is not None and b[0] <= x <= b[2] and b[1] <= y <= b[3]

    def _on_motion(self, e):
        on = self._in_orb(e.x, e.y)
        over_abort = self._in_abort(e.x, e.y)
        chip = self.mode == "idle" and self.page_enabled() and any(
            x0 <= e.x <= x1 and y0 <= e.y <= y1 for x0, y0, x1, y1, _t in self._hits)
        self.configure(cursor="hand2" if (on and self._can_scan()) or chip or over_abort else "")
        if over_abort != self.abort_hover:
            self.abort_hover = over_abort
            self._draw()
        self._set_hover(on)

    def _on_click(self, e):
        if self._in_abort(e.x, e.y):
            self.request_abort()
            return
        if self._in_orb(e.x, e.y):
            if self._can_scan():
                self.start()
            return
        if self.mode != "idle" or not self.page_enabled():
            return
        for x0, y0, x1, y1, key in self._hits:
            if x0 <= e.x <= x1 and y0 <= e.y <= y1:
                self.toggle_step(key)
                self._draw()
                return


class CleanerScanOrb(ScanOrb):
    """Quick clean's scan screen: the categories (tick boxes) and the space found."""

    def on_cover(self, covered):
        self.tab.covered = covered
        page = getattr(self.tab.app, "cleanup", None)
        if page is not None:
            page.sync_bar()

    def __init__(self, tab):
        self.tab = tab
        super().__init__(tab, tab.app)

    def steps(self):
        return [(t["id"], t["label"]) for t in CLEAN_TARGETS]

    def step_result(self, key):
        d = self.tab.data.get(key)
        if d is None:
            return None
        if d.get("error"):
            return "error", "bad"
        return fmt_clean_size(sum(it["bytes"] for it in d["items"])), None

    def step_tick(self, key):
        return bool(self.tab.cat_tick[key])

    def toggle_step(self, key):
        self.tab.toggle_category(key)

    def busy_here(self):
        return self.tab.scanning

    def page_enabled(self):
        return self.tab.enabled

    def start(self):
        self.tab.start_analyze()

    def request_abort(self):
        self.tab.abort_scan()

    def idle_hint(self):
        return "Clears temp files, browser caches and the Recycle Bin. Nothing is deleted until you choose."

    def scan_hint(self, revealed):
        found = 0
        for t in CLEAN_TARGETS[:revealed]:
            d = self.tab.data.get(t["id"])
            if d and not d.get("error"):
                found += sum(it["bytes"] for it in d["items"])
        return f"{fmt_clean_size(found)} found so far"

    def finish_lines(self, total, failed):
        return (fmt_clean_size(total), "can be cleaned") if total else ("All clean", "")

    def finish_hint(self, total, failed):
        return "Some places couldn't be read - the results say which." if failed else "Here's what was found"


class DriverScanOrb(ScanOrb):
    """The Drivers page's scan screen: the app's logo with 'Scan Drivers' in the orb, and the
    scan's steps (installed drivers, Windows Update, then Intel, NVIDIA and AMD) below."""

    START_LABEL = "Scan Drivers"
    MIN_SCAN_S = 3.0
    STEPS = [("installed", "Installed drivers"), ("wu", "Windows Update"), ("intel", "Intel devices"),
             ("nvidia", "NVIDIA graphics"), ("amd", "AMD graphics")]

    def __init__(self, app, host):
        self._logos = {}
        super().__init__(host, app)

    def steps(self):
        return self.STEPS

    def step_result(self, key):
        return self.app._drv_steps.get(key)

    def busy_here(self):
        return self.app._drv["state"] == "scanning"

    def start(self):
        self.app.start_scan()

    def request_abort(self):
        self.app.abort_driver_scan()

    def step_tau(self, i):
        return (1.5, 15.0, 3.0, 3.0, 2.0)[i] if i < 5 else 1.2   # Windows Update is the slow one

    def idle_hint(self):
        return ("Checks Windows Update, then Intel, NVIDIA and AMD themselves, for newer drivers. "
                "Nothing is installed unless you choose it.")

    def scan_hint(self, revealed):
        """e.g. '261 drivers installed · 1 update on Windows Update', as the ring gets there."""
        done = {k for k, _l in self.STEPS[:revealed]}
        parts = []
        installed = self.app._drv_steps.get("installed")
        if "installed" in done and installed and installed[1] != "bad":
            parts.append(f"{installed[0].split()[0]} drivers installed")
        wu = self.app._drv_steps.get("wu")
        if "wu" in done and wu and wu[1] != "bad":
            parts.append(f"{wu[0]} on Windows Update" if wu[0][:1].isdigit() else "nothing new on Windows Update")
        return " · ".join(parts) if parts else "Reading your installed drivers"

    def finish_lines(self, total, failed):
        if failed:
            return "Check failed", "the details say why"
        if total:
            return str(total), f"driver update{'s' if total != 1 else ''} available"
        return "Up to date", ""

    def finish_hint(self, total, failed):
        return "The search didn't finish." if failed else "Here's what was found"

    def _logo(self, target):
        """The app's logo at the embedded size closest to target pixels."""
        best = min(((abs(size / sub - target), size, sub) for size in (256, 128, 64, 48) for sub in (1, 2, 3)))
        key = best[1:]
        img = self._logos.get(key)
        if img is None:
            base = tk.PhotoImage(master=self, data=APP_ICON_PNG[key[0]])
            img = self._logos[key] = base.subsample(key[1]) if key[1] > 1 else base
        return img

    def draw_idle_center(self, cx, cy, rr, ready):
        self.create_image(cx, cy - rr * 0.16, image=self._logo(rr * 0.78))
        self.create_text(cx, cy + rr * 0.50, text=self.START_LABEL, font=self._font("label", rr * 0.14),
                         fill=self.app.c["text"] if ready else self.app.c["muted"])


class PackageScanOrb(ScanOrb):
    """The scan screen of the Programs, Python, .NET and VC++ pages: the page's own logo tile
    in the orb, which takes its colours from that logo."""

    COLOURS = {   # kind: (OUTER, INNER, GLOW, RIM, RING)
        "programs": ("#2b3fc2", "#7c5cff", "#6d5dfc", "#9db4ff", "#4c8dff"),
        "python": ("#1d3f7a", "#4f8fe0", "#3f7fd9", "#9cc3ff", "#ffd43b"),     # blue, with Python's yellow
        "dotnet": ("#3b1fa3", "#a97bff", "#7b4fe8", "#d2bcff", "#c4a7ff"),
        "vcredist": ("#6d2bbf", "#f472b6", "#c04fd0", "#fbc6e3", "#f9a8d4"),
    }
    CHECK_STEP = {"programs": "winget: newer versions", "python": "Python releases",
                  "dotnet": ".NET releases", "vcredist": "Visual C++ versions"}
    LABELS = {"Programs": "Scan Programs", "Python": "Scan Python", ".NET": "Scan .NET",
              "VC++": "Scan VC++"}

    def __init__(self, tab):
        self.tab, self.kind = tab, tab.cfg["kind"]
        self.INFO_KEY = self.kind
        self.grad = UPDATER_LOGOS.get(self.kind, UPDATER_GRADIENT)
        self.OUTER, self.INNER, self.GLOW, self.RIM, self.RING = self.COLOURS.get(self.kind, self.COLOURS["programs"])
        self.START_LABEL = self.LABELS.get(tab.label, "Scan")
        super().__init__(tab, tab.app)

    def steps(self):
        out = [("check", self.CHECK_STEP.get(self.kind, "Newer versions")), ("match", "Installed apps")]
        if self.kind == "programs":
            out.append(("deep", "Deeper search"))        # apps winget can't compare, by name
        return out

    def step_result(self, key):
        return self.tab._steps.get(key)

    def busy_here(self):
        return self.tab.checking

    def page_enabled(self):
        return self.tab.enabled

    def start(self):
        self.tab.start_check()

    def request_abort(self):
        self.tab.abort_check()

    def step_tau(self, i):
        return ((12.0 if self.kind == "programs" else 5.0), 2.0, 30.0)[i] if i < 3 else 1.2

    def idle_hint(self):
        return self.tab.cfg["idle_sub"] + " Nothing is installed unless you choose it."

    def scan_hint(self, revealed):
        res = self.tab._steps.get("check")
        deep = getattr(self.tab, "_deep_progress", None)
        if revealed >= 2 and deep and res and res[1] != "bad":
            return (f"{res[0][:1].upper()}{res[0][1:]} · searching deeper for the apps winget can't compare "
                    f"({deep[0]} of {deep[1]})")
        if revealed >= 1 and res and res[1] != "bad":
            return f"{res[0][:1].upper()}{res[0][1:]} · matching them with your installed apps"
        return self.tab.cfg["busy_sub"]

    def finish_lines(self, total, failed):
        if failed:
            return "Check failed", "the details say why"
        if total:
            noun = self.tab.cfg.get("noun", ("update", "updates"))   # e.g. "outdated programs"
            return str(total), noun[0 if total == 1 else 1]
        return "Up to date", ""

    def finish_hint(self, total, failed):
        return "The check didn't finish." if failed else "Here's what was found"

    def draw_idle_center(self, cx, cy, rr, ready):
        s = rr * 0.80
        self._tile(cx, cy - rr * 0.14, s)
        self.create_text(cx, cy + rr * 0.52, text=self.START_LABEL, font=self._font("label", rr * 0.14),
                         fill=self.app.c["text"] if ready else self.app.c["muted"])

    def _tile(self, cx, cy, s):
        """The page's logo tile (as on the page header): a lit gradient tile, a soft inner glow,
        circular update arrows and the page's own symbol. The arrows turn while the orb is
        pointed at."""
        px = self.px
        g0, g1 = self.grad
        rad = s * 0.24
        round_rect(self, cx - s / 2 + px(3), cy - s / 2 + px(7), cx + s / 2 + px(3), cy + s / 2 + px(7), rad,
                   fill=blend(self.OUTER, "#000000", 0.45), outline="")                      # drop shadow
        if self._p_now is not None and paint_updater_tile(self._p_now, self.kind, cx, cy, s, self.spin):
            return
        if self._p_now is not None:                # smooth gradient, lit from the top left
            self._p_now.rrect_radial(cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2, rad, g1, g0,
                                     cx - s * 0.05, cy - s * 0.06, 0.5)
        else:
            n = 10
            for i in range(n):                     # (stepped, when drawn straight onto the canvas)
                f = 1 - i / n * 0.55
                w = s * f
                ox, oy = -s * 0.10 * (1 - f), -s * 0.12 * (1 - f)
                round_rect(self, cx + ox - w / 2, cy + oy - w / 2, cx + ox + w / 2, cy + oy + w / 2, rad * f,
                           fill=blend(g1, g0, i / (n - 1)), outline="")
        round_rect(self, cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2, rad, fill="",
                   outline=blend(g0, "#ffffff", 0.45), width=max(1, px(1.5)))
        self.create_oval(cx - s * 0.36, cy - s * 0.36, cx + s * 0.36, cy + s * 0.36,
                         fill=blend(blend(g0, g1, 0.5), "#ffffff", 0.10), outline="")
        r, w = s * 0.29, max(3, px(4))                     # circular update arrows
        self.create_arc(cx - r, cy - r, cx + r, cy + r, start=20, extent=140, style="arc", outline="#ffffff", width=w)
        self.create_arc(cx - r, cy - r, cx + r, cy + r, start=200, extent=140, style="arc", outline="#ffffff", width=w)
        for ang in (160, 340):
            a = math.radians(ang)
            hx, hy = cx + r * math.cos(a), cy - r * math.sin(a)
            t, k = a + math.pi / 2, s * 0.09
            self.create_polygon(hx + math.cos(t) * k, hy - math.sin(t) * k,
                                hx + math.cos(t + 2.4) * k, hy - math.sin(t + 2.4) * k,
                                hx + math.cos(t - 2.4) * k, hy - math.sin(t - 2.4) * k,
                                fill="#ffffff", outline="")
        UpdaterLogo._symbol(self, cx, cy, s, g1)


class StartupScanOrb(ScanOrb):
    """The Startup Apps page's scan screen: an animated power symbol in the orb (see
    draw_idle_center), then three steps: the startup entries, their signatures, and
    Windows' measured impact."""

    OUTER, INNER, GLOW, RIM, RING = "#3b1fa3", "#8b5cf6", "#7b4fe8", "#d2bcff", "#ffa45f"
    START_LABEL = "Scan"

    def __init__(self, tab):
        self.tab = tab
        super().__init__(tab, tab.app)

    def steps(self):
        return [("read", "Startup entries"), ("verify", "Signatures"), ("impact", "Measured impact")]

    def step_result(self, key):
        return self.tab._steps.get(key)

    def busy_here(self):
        return self.tab.scanning

    def page_enabled(self):
        return self.tab.enabled

    def start(self):
        self.tab.start_scan()

    def request_abort(self):
        self.tab.abort_scan()

    def step_tau(self, i):
        return (0.8, 2.5, 1.0)[i] if i < 3 else 1.0

    def idle_hint(self):
        return ("See which apps start when you sign in, how they're signed, and how much they slow it "
                "down. Nothing changes until you press Apply.")

    def scan_hint(self, revealed):
        return "Reading startup entries and checking each app's signature"

    def finish_lines(self, total, failed):
        if failed:
            return "Scan failed", "the details say why"
        return str(total), "start at sign-in" if total != 1 else "starts at sign-in"

    def finish_hint(self, total, failed):
        return "The scan didn't finish." if failed else "Here's what starts with Windows"

    def draw_idle_center(self, cx, cy, rr, ready):
        """The power symbol, still, in the page's text colour, with Scan under it."""
        p = self._p_now
        c = self.app.c
        R = rr * 0.34                                       # the ring's radius
        py = cy - rr * 0.12
        ink = c["text"] if ready else c["muted"]
        wd = rr * 0.085
        if p is not None:
            gap = 38                                        # degrees each side of the top left open
            p.arc(cx - R, py - R, cx + R, py + R, 90 + gap, 360 - 2 * gap, ink, wd)
            p.line((cx, py - R * 1.18, cx, py - R * 0.18), ink, wd)
        else:                                               # (only if drawn without a painter)
            self.create_arc(cx - R, py - R, cx + R, py + R, start=128, extent=284, style="arc",
                            outline=ink, width=max(2, int(wd)))
            self.create_line(cx, py - R * 1.18, cx, py - R * 0.18, fill=ink, width=max(2, int(wd)))
        self.create_text(cx, cy + rr * 0.52, text=self.START_LABEL, font=self._font("label", rr * 0.16),
                         fill=ink)


class UninstallScanOrb(ScanOrb):
    """The Uninstaller's scan screen: a bin in the orb, then two steps: reading the
    installed programs, and which of them can be removed."""

    OUTER, INNER, GLOW, RIM, RING = "#3b1fa3", "#8b5cf6", "#7b4fe8", "#d2bcff", "#f472b6"
    START_LABEL = "Scan"
    MIN_SCAN_S = 2.2
    INFO_KEY = "uninstall"

    def __init__(self, tab):
        self.tab = tab
        super().__init__(tab, tab.app)

    def steps(self):
        return [("read", "Installed programs"), ("remove", "Removable")]

    def step_result(self, key):
        return self.tab._steps.get(key)

    def busy_here(self):
        return self.tab.scanning

    def page_enabled(self):
        return self.tab.enabled

    def start(self):
        self.tab.start_scan(show=True)

    def request_abort(self):
        self.tab.abort_scan()

    def step_tau(self, i):
        return 1.5

    def idle_hint(self):
        return ("Lists every program installed on this PC, with its size and date. "
                "Nothing is removed until you choose it.")

    def scan_hint(self, revealed):
        return "Reading the list of installed programs"

    def finish_lines(self, total, failed):
        if failed:
            return "Scan failed", "the details say why"
        return str(total), "program installed" if total == 1 else "programs installed"

    def finish_hint(self, total, failed):
        return "The scan didn't finish." if failed else "Here's what's installed"

    def draw_idle_center(self, cx, cy, rr, ready):
        """A bin (line drawing, the page's text colour), with Scan under it."""
        c = self.app.c
        ink = c["text"] if ready else c["muted"]
        draw_info_icon(self, "trash", cx, cy - rr * 0.10, rr * 0.62, ink)
        self.create_text(cx, cy + rr * 0.52, text=self.START_LABEL, font=self._font("label", rr * 0.16),
                         fill=ink)


class CleanerTab(ttk.Frame):
    """Cleaner: categories on the left, everything inside the selected one on the right.
    Scanning is read-only; only the items you tick are deleted when you press Clean."""

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(10), 0, 0))
        self.app, self.enabled = app, True
        self.data = {}                                    # tid -> {"items": [...], "error": str|None}
        self.cat_tick = {t["id"]: t["default"] for t in CLEAN_TARGETS}
        self.ticked = {}                                  # tid -> set of item indexes
        self.sel = CLEAN_TARGETS[0]["id"]
        self.scanning = False
        self._auto_done = False

        card = tk.Frame(self, highlightthickness=1, bd=0)
        card.pack(fill="both", expand=True)
        app._cards.append(card)
        self.card = card
        # The results panel, as in the mockup: a header (title, search, the Quick clean / Deep
        # scan tabs), the grouped list and the detail pane, and a footer, all in one card.
        self.query = ""
        card.rowconfigure(1, weight=1)
        card.columnconfigure(0, weight=5, uniform="clean")
        card.columnconfigure(2, weight=7, uniform="clean")
        self.head = ResultsHeader(card, app, "Quick clean", [("Quick clean", "broom", None), ("Deep scan", "search", None)],
                                  on_tab=self._on_tab, on_search=self._on_search, placeholder="Search items")
        self.head.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(px(4), 0))
        self.cats = CleanCategoryList(card, self)
        self.cats.grid(row=1, column=0, sticky="nsew")
        self.divider = tk.Frame(card, width=1, bd=0, highlightthickness=0)
        self.divider.grid(row=1, column=1, sticky="ns")
        right = ttk.Frame(card, style="Card.TFrame", padding=(px(34), px(24), px(14), px(6)))
        right.grid(row=1, column=2, sticky="nsew")
        self.dhead = CleanDetailHead(right, self)
        self.dhead.pack(fill="x", padx=(0, px(20)))
        self.title = ttk.Label(right, text="")            # (the name is drawn by dhead)
        self.about = ttk.Label(right, text="", style="CardMuted.TLabel", justify="left")
        self.about.pack(anchor="w", fill="x", pady=(px(12), px(16)), padx=(0, px(20)))
        right.bind("<Configure>", lambda e: self.about.configure(wraplength=max(px(200), e.width - px(70))))
        self.rule = tk.Frame(right, height=1, bd=0, highlightthickness=0)   # (not shown: rows have hairlines)
        self.items = CleanItemList(right, self)
        self.items.pack(fill="both", expand=True)

        # the strip along the bottom: a note, what's chosen, Scan again and Clean
        self.foot = ResultsFooter(card, app, self.start_analyze, self.start_clean)
        self.foot.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(0, px(6)))
        self.select(self.sel)
        # The SCAN screen covers the results until a scan has run (see ScanOrb).
        self._freed = ""                                 # "Freed 2.8 GB", shown during the rescan
        self.orb = CleanerScanOrb(self)
        self.orb.place(x=0, y=0, relwidth=1, relheight=1)
        self.orb.kick()

    # ---- state -----------------------------------------------------------------------
    def _label(self, tid):
        return next(t["label"] for t in CLEAN_TARGETS if t["id"] == tid)

    def cat_state(self, tid):
        d = self.data.get(tid)
        if d is None or d.get("error"):
            return "on" if self.cat_tick[tid] else "off"
        n, k = len(d["items"]), len(self.ticked.get(tid, ()))
        if not n:
            return "on" if self.cat_tick[tid] else "off"
        return "on" if k == n else "part" if k else "off"

    def selected_ids(self):
        out = []
        for t in CLEAN_TARGETS:
            tid = t["id"]
            d = self.data.get(tid)
            if (d is None and self.cat_tick[tid]) or (d is not None and self.ticked.get(tid)):
                out.append(tid)
        return out

    def _selection(self):
        """[(tid, item)] for every ticked item."""
        out = []
        for t in CLEAN_TARGETS:
            tid = t["id"]
            d = self.data.get(tid)
            if d and not d.get("error"):
                out += [(tid, d["items"][i]) for i in sorted(self.ticked.get(tid, ()))]
        return out

    def selected_bytes(self):
        return sum(it["bytes"] for _tid, it in self._selection())

    def toggle_category(self, tid):
        if not self.enabled:
            return
        d = self.data.get(tid)
        on = self.cat_state(tid) != "on"
        self.cat_tick[tid] = on
        if d is not None and not d.get("error"):
            self.ticked[tid] = set(range(len(d["items"]))) if on else set()
        self.select(tid)

    def _on_tab(self, i):
        page = getattr(self.app, "cleanup", None)
        if i == 1 and page is not None:
            self.head.set_tabs(active=0)                  # (this panel stays on Quick clean)
            page.show(page.junk)
            page.junk.panel.head.slide_from(0, 1)
            page.junk.panel.list.enter()

    def _on_search(self, q):
        self.query = q
        self.items.reset()
        self.refresh()

    def set_tids(self, tids, on):
        """Tick (or untick) whole categories."""
        if not self.enabled:
            return
        for tid in tids:
            self.cat_tick[tid] = on
            d = self.data.get(tid)
            if d is not None and not d.get("error"):
                self.ticked[tid] = set(range(len(d["items"]))) if on else set()
        self.refresh()

    def set_all(self, on):
        self.set_tids([t["id"] for t in CLEAN_TARGETS], on)

    def toggle_item(self, tid, i):
        if not self.enabled:
            return
        s = self.ticked.setdefault(tid, set())
        s.symmetric_difference_update({i})
        d = self.data.get(tid)
        if d is not None:
            self.cat_tick[tid] = len(s) == len(d["items"]) and bool(s)
        self.refresh()

    def select(self, tid):
        changed = tid != self.sel
        self.sel = tid
        self.title.configure(text=self._label(tid))
        self.about.configure(text=CLEAN_ABOUT.get(tid, ""))
        if changed:
            self.items.reset()
        self.refresh()

    def refresh(self):
        self.cats.redraw()
        self.items.redraw()
        sel = self._selection()
        b = sum(it["bytes"] for _t, it in sel)
        self.dhead.redraw()
        if self.scanning:
            note = "Scanning\u2026 nothing is deleted while scanning."
        elif not self.data:
            note = "Scan to see what can be cleaned. Nothing is deleted until you press Clean."
        else:
            note = "Scanning only reads. Only what you tick is deleted, after asking."
        ready = self.enabled and not self.scanning
        self.foot.update_state(note, f"{fmt_clean_size(b)} selected" if self.data else "",
                               ("Scan again" if self.data else "Scan", ready),
                               ("Clean", bool(ready and sel)))

    def set_enabled(self, enabled):
        self.enabled = enabled
        self.refresh()
        if hasattr(self, "orb"):
            self.orb._draw()                             # SCAN dims while another task runs

    def apply_colors(self, c):
        self.divider.configure(bg=blend(c["surface"], c["text"], 0.11))
        self.rule.configure(bg=blend(c["surface"], c["border"], 0.9))
        self.cats.redraw()
        self.items.redraw()
        self.head.redraw()
        self.dhead.redraw()
        self.foot.redraw()
        self.orb._draw()

    def log(self, msg):
        self.app.log(msg)

    # ---- scan (read-only) -------------------------------------------------------------
    def start_analyze(self):
        if self.app.busy or self.scanning:
            return
        self._auto_done = True
        self.scanning = True
        self.data = {}
        self._cancel = threading.Event()                 # set by Abort Scan
        self.items.reset()
        self.app._set_busy(True, "Scanning for files you can clean (nothing is deleted)...")
        self.refresh()
        self.orb.begin_scan(self._freed)                 # the SCAN screen comes down and animates
        self._freed = ""
        self.app.run_task(self._analyze_worker, (self._cancel,))

    def _analyze_worker(self, cancel):
        n = len(CLEAN_TARGETS)
        failed = 0
        for k, t in enumerate(CLEAN_TARGETS):
            if cancel.is_set():
                break
            tid = t["id"]
            try:
                items, err = clean_items(tid, cancel), None
            except Exception as exc:
                items, err = [], str(exc)
                failed += 1
            self.app.ui(lambda tid=tid, items=items, err=err: self._got(tid, items, err))
            self.app.progress_to((k + 1) / n, cap=(k + 1) / n, speed=0.5)
        self.app.ui(lambda: self._analyze_done(failed))

    def abort_scan(self):
        """Abort Scan: stop reading (the scan only reads, so nothing needs undoing) and go back
        to the SCAN button. If the reading had already finished and only the animation was
        still catching up, its results are dropped the same way."""
        cancel = getattr(self, "_cancel", None)
        if cancel is None or cancel.is_set() or self.orb.mode != "scan":
            return
        cancel.set()
        self.log("Cleaner scan aborted.")
        if not self.scanning:
            self.app.status.set("Scan aborted. Nothing was changed.")
            self._aborted()
        else:
            self.app.status.set("Aborting the scan...")   # the worker stops at its next check

    def _aborted(self):
        self.data, self.ticked = {}, {}
        self.items.reset()
        self.refresh()
        self.orb.abort()

    def _got(self, tid, items, err):
        if self._cancel.is_set():                       # arrived after Abort Scan: dropped
            return
        self.data[tid] = {"items": items, "error": err}
        self.ticked[tid] = set(range(len(items))) if self.cat_tick[tid] else set()
        if err:
            self.log(f"ERROR: {self._label(tid)}: could not read: {err}")
        if tid == self.sel:
            self.items.reset()
        self.refresh()

    def _analyze_done(self, failed):
        self.scanning = False
        if self._cancel.is_set():                       # Abort Scan was pressed
            self.app._set_busy(False, "Scan aborted. Nothing was changed.", ok=None)
            self._aborted()
            return
        total = sum(it["bytes"] for d in self.data.values() if not d.get("error") for it in d["items"])
        b = self.selected_bytes()
        self.log(f"Cleaner scan: {fmt_clean_size(total)} found, {fmt_clean_size(b)} selected.")
        self.app.dash_record("cleaner", bytes=b, err=bool(failed))
        self.app._set_busy(False, f"Found {fmt_clean_size(total)} you can clean - {fmt_clean_size(b)} selected."
                           if not failed else "Scan finished, but some places couldn't be read.", ok=not failed)
        self.refresh()
        self.orb.finish(total, failed)                   # the amount pops up, then the results show

    # ---- clean -------------------------------------------------------------------------
    def start_clean(self):
        sel = self._selection()
        if self.app.busy or self.scanning or not sel:
            return
        tids = sorted({tid for tid, _it in sel}, key=[t["id"] for t in CLEAN_TARGETS].index)
        size = fmt_clean_size(sum(it["bytes"] for _t, it in sel))
        parts = [f"Delete {len(sel)} item{'s' if len(sel) != 1 else ''} ({size}) from: "
                 + ", ".join(self._label(t) for t in tids) + "."]
        cookies = [self._label(t) for t in tids if t.endswith("_cookies")]
        if cookies:
            parts.append("Deleting cookies (" + ", ".join(cookies) + ") signs you out of websites.")
        if "recycle" in tids:
            parts.append("Emptying the Recycle Bin is permanent. Those files cannot be restored.")
        running = running_processes()
        busy_browsers = [nm for exe, nm in (("chrome.exe", "Chrome"), ("msedge.exe", "Edge"))
                         if exe in running and any(PROCESS_FOR.get(t) == exe for t in tids)]
        if busy_browsers:
            parts.append(" and ".join(busy_browsers) + " is open, so files it is using will be skipped. "
                         "Close it first for a full clean.")
        if not messagebox.askyesno("Clean", "\n\n".join(parts) + "\n\nContinue?",
                                   icon="warning" if (cookies or "recycle" in tids) else "question",
                                   default="no" if (cookies or "recycle" in tids) else "yes", parent=self.app):
            self.log("Clean cancelled.")
            return
        self.app._set_busy(True, "Cleaning...")
        self.refresh()
        self.app.run_task(self._clean_worker, (sel,), critical=True)

    def _clean_worker(self, sel):
        freed = files = skipped = failed = 0
        for k, (tid, it) in enumerate(sel):
            try:
                st = clean_item(tid, it)
                freed += st["bytes"]
                files += st["files"]
                skipped += st["skipped"]
                for e in st["errors"][:2]:
                    self.log(f"Skipped: {e}")
            except Exception as exc:
                failed += 1
                self.log(f"ERROR: {self._label(tid)} - {it['label']}: {exc}")
            self.app.progress_to((k + 1) / len(sel), cap=(k + 1) / len(sel), speed=0.5)
        msg = f"Freed {fmt_clean_size(freed)} from {files:,} files"
        if skipped:
            msg += f"; {skipped:,} in use or protected were skipped"
        self.log(f"[OK] Cleaner: {msg}.")
        if freed or files:
            add_history(f"Cleaned up {fmt_clean_size(freed)}", f"{files:,} files: "
                        + ", ".join(sorted({it['label'] for _t, it in sel}))[:300], "clean")

        def done():
            self.app._set_busy(False, msg + "." if not failed else msg + " - some items failed, see log.",
                               ok=not failed)
            self._freed = f"Freed {fmt_clean_size(freed)}"   # shown while the rescan runs
            self.after(300, self.start_analyze)           # show what is left
        self.app.ui(done)


class ModernSlider(tk.Canvas):
    """Rounded 0-100 slider: filled track + round knob. Click or drag to change."""

    def __init__(self, parent, px, command=None, value=0):
        self.px_ = px
        super().__init__(parent, height=px(30), highlightthickness=0, bd=0, cursor="hand2")
        self.command, self.value = command, value
        self.col = dict(bg="#000000", track="#333333", fill="#4c8dff")
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Button-1>", self._mouse)
        self.bind("<B1-Motion>", self._mouse)

    def set_colors(self, bg, track, fill):
        self.col = dict(bg=bg, track=track, fill=fill)
        self.configure(bg=bg)
        self._draw()

    def get(self):
        return self.value

    def set(self, v, notify=True):
        v = max(0, min(100, int(round(float(v)))))
        changed = v != self.value
        self.value = v
        self._draw()
        if notify and changed and self.command:
            self.command(v)

    def _mouse(self, e):
        pad = self.px_(12)
        w = max(1, self.winfo_width() - 2 * pad)
        self.set((e.x - pad) / w * 100)

    def _draw(self):
        self.delete("all")
        px, c = self.px_, self.col
        w, h = self.winfo_width(), self.winfo_height()
        if w < 10:
            return
        pad, cy, th = px(12), h / 2, px(6)
        x = pad + (w - 2 * pad) * self.value / 100
        round_rect(self, pad, cy - th / 2, w - pad, cy + th / 2, th / 2, fill=c["track"], outline="")
        if self.value > 0:
            round_rect(self, pad, cy - th / 2, max(x, pad + th), cy + th / 2, th / 2, fill=c["fill"], outline="")
        k = px(9)
        self.create_oval(x - k, cy - k, x + k, cy + k, fill=c["fill"], outline="")
        self.create_oval(x - k + px(4), cy - k + px(4), x + k - px(4), cy + k - px(4), fill=c["bg"], outline="")


# --------------------------------------------------------------------------
# Shutdown scheduler (backend): uses Windows' own timer (shutdown /s /t), so the
# shutdown happens even if this app is closed. shutdown /a cancels it.
# --------------------------------------------------------------------------
SHUTDOWN_EXE = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "shutdown.exe")
ERROR_NO_SHUTDOWN_IN_PROGRESS = 1116


def schedule_shutdown(seconds):
    """Ask Windows to shut down in `seconds`. Any earlier pending shutdown is replaced.
    Returns (ok, message)."""
    seconds = int(max(1, min(SHUTDOWN_MAX_SECONDS, seconds)))
    run_cmd([SHUTDOWN_EXE, "/a"], timeout=30)          # clear an old one (error if none: fine)
    rc, out, err = run_cmd([SHUTDOWN_EXE, "/s", "/t", str(seconds),
                            "/c", "Scheduled shutdown set in PRO Driver Updater."], timeout=30)
    if rc == 0:
        return True, ""
    return False, (err or out or f"shutdown.exe exit code {rc}").strip()


def cancel_shutdown():
    """Cancel a pending Windows shutdown. Returns (ok, message); ok is also True when
    nothing was pending (there is nothing left to cancel)."""
    rc, out, err = run_cmd([SHUTDOWN_EXE, "/a"], timeout=30)
    if rc in (0, ERROR_NO_SHUTDOWN_IN_PROGRESS):
        return True, "" if rc == 0 else "no shutdown was pending"
    return False, (err or out or f"shutdown.exe exit code {rc}").strip()


POWER_ACTIONS = {          # action: (verb, noun, what Windows does to open programs)
    "shutdown": ("shut down", "Shutdown", "closes open programs"),
    "restart": ("restart", "Restart", "closes open programs"),
    "sleep": ("go to sleep", "Sleep", "keeps your programs open"),
    "hibernate": ("hibernate", "Hibernate", "saves your programs to disk and turns off"),
}
POWER_TASK = "Scheduled power action"        # Task Scheduler task (in STARTUP_TASK_PATH) for sleep/hibernate


def hibernate_available():
    """Is hibernation turned on? (powercfg lists it as available.)"""
    try:
        rc, out, _err = run_cmd(["powercfg", "/a"], timeout=30)
    except (OSError, subprocess.TimeoutExpired):
        return True                                  # can't tell: let Windows decide
    if "sleep states" not in out.lower():            # not English: can't read it, let Windows decide
        return True
    avail = out.replace("\r", "").split("\n\n")[0]   # the "available" part comes first
    return bool(re.search(r"\bHibernat", avail, re.I))


def _cancel_power_task():
    _powershell(f"Unregister-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName "
                f"{_ps_quote(POWER_TASK)} -Confirm:$false -ErrorAction SilentlyContinue", timeout=60)


def schedule_power(action, seconds):
    """Ask Windows to shut down / restart / sleep / hibernate in `seconds`, replacing anything
    scheduled before. Shut down and restart use Windows' own timer; sleep and hibernate a
    one-off Task Scheduler task. Both work even if this app is closed. Returns (ok, message)."""
    seconds = int(max(1, min(SHUTDOWN_MAX_SECONDS, seconds)))
    run_cmd([SHUTDOWN_EXE, "/a"], timeout=30)                  # clear an old one (error if none: fine)
    _cancel_power_task()
    if action in ("shutdown", "restart"):
        rc, out, err = run_cmd([SHUTDOWN_EXE, "/s" if action == "shutdown" else "/r", "/t", str(seconds),
                                "/c", f"Scheduled {action} set in PRO Driver Updater."], timeout=30)
        return (True, "") if rc == 0 else (False, (err or out or f"shutdown.exe exit code {rc}").strip())
    if action == "hibernate" and not hibernate_available():
        return False, ("Hibernation is turned off on this PC. Turn it on with 'powercfg /hibernate on' "
                       "(as administrator), or choose Sleep instead.")
    return _register_power_task(action, seconds)


def _register_power_task(action, seconds):
    """The one-off Task Scheduler task that puts the PC to sleep or hibernates it."""
    if action == "sleep":
        exe = "powershell.exe"
        args = ("-NoProfile -WindowStyle Hidden -Command \"Add-Type -AssemblyName System.Windows.Forms; "
                "[System.Windows.Forms.Application]::SetSuspendState('Suspend', $false, $false)\"")
    else:
        exe, args = SHUTDOWN_EXE, "/h"
    script = (
        "$ErrorActionPreference='Stop'; $u=\"$env:USERDOMAIN\\$env:USERNAME\";"
        f" $a=New-ScheduledTaskAction -Execute {_ps_quote(exe)} -Argument {_ps_quote(args)};"
        f" $t=New-ScheduledTaskTrigger -Once -At ((Get-Date).AddSeconds({seconds}));"
        " $p=New-ScheduledTaskPrincipal -UserId $u -LogonType Interactive -RunLevel Limited;"
        " $s=New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries;"
        f" Register-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName {_ps_quote(POWER_TASK)}"
        " -Description 'Set in PRO Driver Updater (Shutdown Scheduler).'"
        " -Action $a -Trigger $t -Principal $p -Settings $s -Force | Out-Null")
    try:
        rc, out, err = _powershell(script, timeout=60)
    except (OSError, subprocess.TimeoutExpired) as e:
        return False, str(e)
    return (True, "") if rc == 0 else (False, (err or out or "Task Scheduler refused")[:300])


def cancel_power():
    """Cancel whatever is scheduled (Windows' timer and the sleep/hibernate task)."""
    try:
        _cancel_power_task()
    except (OSError, subprocess.TimeoutExpired):
        pass
    return cancel_shutdown()


def fmt_left(secs):
    secs = max(0, int(secs))
    h, rem = divmod(secs, 3600)
    m, s_ = divmod(rem, 60)
    return f"{h} h {m:02d} min {s_:02d} s" if h else f"{m} min {s_:02d} s"


def fmt_when(ts):
    t = datetime.datetime.fromtimestamp(ts)
    today = datetime.date.today()
    day = ("today" if t.date() == today else
           "tomorrow" if t.date() == today + datetime.timedelta(days=1) else t.strftime("%a %d %b"))
    return f"{day} at {t.strftime('%I:%M %p').lstrip('0')}"


class ShutdownTab(ttk.Frame):
    """Auto shutdown: pick a time of day (or a countdown) from drop-downs and Windows
    turns the PC off then. Shows a live countdown and can cancel it."""

    HOURS12 = [str(h) for h in range(1, 13)]
    HOURS24 = [str(h) for h in range(0, 24)]
    MINUTES = [f"{m:02d}" for m in range(60)]

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(14), 0, 0))
        self.app = app
        self._tick = None
        self.combos = []

        card = tk.Frame(self, highlightthickness=1, bd=0)
        card.pack(fill="x")
        app._cards.append(card)
        inner = ttk.Frame(card, style="Card.TFrame", padding=(px(22), px(18)))
        inner.pack(fill="x")

        ttk.Label(inner, text="Auto shutdown", style="CardText.TLabel",
                  font=(HEAD, 11, "bold")).pack(anchor="w")
        ttk.Label(inner, text="Choose what Windows should do and when. You can cancel it any time "
                              "before then, and you get a minute's warning while this app is open.",
                  style="CardMuted.TLabel").pack(anchor="w", pady=(px(2), px(12)))

        saved = app.settings.get("shutdown_action")
        self.action = tk.StringVar(value=saved if saved in POWER_ACTIONS else "shutdown")
        acts = ttk.Frame(inner, style="Card.TFrame")
        acts.pack(anchor="w", pady=(0, px(10)))
        for value, (_verb, noun, _what) in POWER_ACTIONS.items():
            ttk.Radiobutton(acts, text=noun, value=value, variable=self.action, style="Card.TRadiobutton",
                            command=self._action_changed).pack(side="left", padx=(0, px(22)))
        self._warn_win = None

        self.mode = tk.StringVar(value="time")
        modes = ttk.Frame(inner, style="Card.TFrame")
        modes.pack(anchor="w")
        for value, label in (("time", "At a specific time"), ("countdown", "After a countdown")):
            ttk.Radiobutton(modes, text=label, value=value, variable=self.mode, style="Card.TRadiobutton",
                            command=self._mode_changed).pack(side="left", padx=(0, px(22)))

        pick = ttk.Frame(inner, style="Card.TFrame")
        pick.pack(anchor="w", pady=(px(14), 0))
        now = datetime.datetime.now() + datetime.timedelta(hours=1)
        self.hour = tk.StringVar(value=str(now.hour % 12 or 12))
        self.minute = tk.StringVar(value="00")
        self.ampm = tk.StringVar(value="PM" if now.hour >= 12 else "AM")
        self.lbl_hour = ttk.Label(pick, text="Hour", style="CardCap.TLabel")
        self.lbl_hour.pack(side="left", padx=(0, px(8)))
        self.cb_hour = self._combo(pick, self.hour, self.HOURS12, 4)
        self.cb_hour.pack(side="left")
        ttk.Label(pick, text="Minute", style="CardCap.TLabel").pack(side="left", padx=(px(18), px(8)))
        self.cb_min = self._combo(pick, self.minute, self.MINUTES, 4)
        self.cb_min.pack(side="left")
        self.cb_ampm = self._combo(pick, self.ampm, ["AM", "PM"], 4)
        self.cb_ampm.pack(side="left", padx=(px(12), 0))

        self.preview = ttk.Label(inner, text="", style="CardText.TLabel")
        self.preview.pack(anchor="w", pady=(px(14), 0))
        self.caution = ttk.Label(inner, text="", style="CardWarn.TLabel")
        self.caution.pack(anchor="w", pady=(px(4), px(14)))

        btns = ttk.Frame(inner, style="Card.TFrame")
        btns.pack(anchor="w")
        self.btn_go = GradientButton(btns, text="Schedule shutdown", style="Accent.TButton",
                                     command=self.schedule)
        self.btn_go.pack(side="left")
        self.btn_cancel = GradientButton(btns, text="Cancel shutdown", command=self.cancel,
                                         state="disabled")
        self.btn_cancel.pack(side="left", padx=(px(10), 0))

        # Status card with the live countdown
        scard = tk.Frame(self, highlightthickness=1, bd=0)
        scard.pack(fill="x", pady=(px(14), 0))
        app._cards.append(scard)
        sin = ttk.Frame(scard, style="Card.TFrame", padding=(px(22), px(16)))
        sin.pack(fill="x")
        ttk.Label(sin, text="STATUS", style="CardCap.TLabel").pack(anchor="w")
        self.status = ttk.Label(sin, text="", style="CardMuted.TLabel", font=(HEAD, 12, "bold"))
        self.status.pack(anchor="w", pady=(px(6), 0))

        for v in (self.hour, self.minute, self.ampm, self.mode):
            v.trace_add("write", lambda *_a: self._update_preview())
        self._mode_changed()
        self._action_changed()
        self.scheduled_action = self.action.get()   # what is actually scheduled (the radios may differ)
        at = app.settings.get("shutdown_at")
        self.target = at if at and at > time.time() + 1 else None
        if not self.target and "shutdown_at" in app.settings:
            app.settings.pop("shutdown_at", None)
            save_settings(app.settings)
        self._refresh_status()

    # ---- widgets ------------------------------------------------------------------
    def _combo(self, parent, var, values, width):
        cb = ttk.Combobox(parent, textvariable=var, values=values, width=width, state="readonly",
                          font=(FONT, 11), justify="center", height=12)
        self.combos.append(cb)
        return cb

    def apply_colors(self, c):
        """Recolour the drop-down lists (their popups are plain Tk listboxes)."""
        for cb in self.combos:
            try:
                pop = cb.tk.eval(f"ttk::combobox::PopdownWindow {cb}")
                cb.tk.call(f"{pop}.f.l", "configure", "-background", c["surface2"],
                           "-foreground", c["text"], "-selectbackground", c["accent"],
                           "-selectforeground", c["accent_text"], "-font", f"{{{FONT}}} 11")
            except tk.TclError:
                pass

    def _mode_changed(self):
        timed = self.mode.get() == "time"
        if timed:
            self.cb_hour.configure(values=self.HOURS12)
            if self.hour.get() not in self.HOURS12:
                self.hour.set("12")
            self.cb_ampm.pack(side="left", padx=(self.app.px(12), 0))
            self.lbl_hour.configure(text="Hour")
        else:
            self.cb_hour.configure(values=self.HOURS24)
            self.cb_ampm.pack_forget()
            self.lbl_hour.configure(text="Hours")
            self.hour.set("1")
            self.minute.set("00")
        self._update_preview()

    # ---- time maths -------------------------------------------------------------
    def _target_from_inputs(self):
        """Seconds from now until the chosen moment, or None if the choice is empty/zero."""
        try:
            h, m = int(self.hour.get()), int(self.minute.get())
        except ValueError:
            return None
        if self.mode.get() == "countdown":
            secs = h * 3600 + m * 60
            return secs if secs >= 60 else None
        h24 = h % 12 + (12 if self.ampm.get() == "PM" else 0)
        now = datetime.datetime.now()
        when = now.replace(hour=h24, minute=m, second=0, microsecond=0)
        if when <= now + datetime.timedelta(seconds=30):        # already passed: tomorrow
            when += datetime.timedelta(days=1)
        return (when - now).total_seconds()

    def _action_changed(self):
        verb, noun, what = POWER_ACTIONS[self.action.get()]
        self.caution.configure(
            text=(f"When the time comes, Windows {what} - save your work before then."
                  if self.action.get() in ("shutdown", "restart") else
                  f"When the time comes, Windows {what}. Unsaved work is kept, but save it anyway."))
        if not getattr(self, "target", None):
            self.btn_go.configure(text=f"Schedule {noun.lower()}")
        self._update_preview()

    def _update_preview(self):
        secs = self._target_from_inputs()
        if secs is None:
            self.preview.configure(text="Pick at least 1 minute.")
            return
        verb = POWER_ACTIONS[self.action.get()][0]
        self.preview.configure(text=f"Your PC will {verb} {fmt_when(time.time() + secs)} "
                                    f"(in {fmt_left(secs).rsplit(' ', 2)[0] if secs >= 3600 else fmt_left(secs)}).")

    # ---- actions -------------------------------------------------------------------
    def schedule(self):
        secs = self._target_from_inputs()
        if secs is None:
            messagebox.showinfo("Auto shutdown", "Pick at least 1 minute.", parent=self.app)
            return
        when = time.time() + secs
        action = self.action.get()
        verb, noun, what = POWER_ACTIONS[action]
        replace = (f"\n\nThis replaces the {POWER_ACTIONS[self.scheduled_action][1].lower()} already "
                   f"scheduled for {fmt_when(self.target)}." if self.target else "")
        lose = (" so any unsaved work will be lost." if action in ("shutdown", "restart") else ".")
        if not messagebox.askyesno(
                f"Schedule {noun.lower()}",
                f"{noun} this PC {fmt_when(when)}?{replace}\n\n"
                f"At that time Windows {what}{lose} This keeps working even if you close this app. "
                "You can cancel it here before then.",
                icon="question", default="yes", parent=self.app):
            return
        self._schedule(action, secs)

    def _schedule(self, action, secs):
        ok, msg = schedule_power(action, secs)
        noun = POWER_ACTIONS[action][1]
        if not ok:
            self.app.log(f"ERROR: could not schedule the {noun.lower()}: {msg}")
            messagebox.showerror("Auto shutdown", f"Windows refused the schedule:\n\n{msg}", parent=self.app)
            return False
        self.target, self.scheduled_action = time.time() + secs, action
        self.app.settings["shutdown_at"] = self.target
        self.app.settings["shutdown_action"] = action
        save_settings(self.app.settings)
        self.app.log(f"{noun} scheduled for {fmt_when(self.target)}.")
        add_history(f"{noun} scheduled for {fmt_when(self.target)}", "Shutdown Scheduler", "power",
                    {"type": "power", "at": self.target})
        self._close_warning()
        self._refresh_status()
        return True

    def cancel(self):
        ok, msg = cancel_power()
        if not ok:
            self.app.log(f"ERROR: could not cancel: {msg}")
            messagebox.showerror("Auto shutdown", f"Could not cancel it:\n\n{msg}", parent=self.app)
            return
        self.app.log(f"Scheduled {POWER_ACTIONS[self.scheduled_action][1].lower()} cancelled."
                     + (f" ({msg})" if msg else ""))
        self._close_warning()
        self._clear()

    def _clear(self):
        self.target = None
        self.app.settings.pop("shutdown_at", None)
        save_settings(self.app.settings)
        self._refresh_status()

    def _refresh_status(self):
        if self._tick:
            self.after_cancel(self._tick)
            self._tick = None
        noun = POWER_ACTIONS[self.scheduled_action][1]
        if not self.target:
            self.status.configure(text="Nothing scheduled.", style="CardMuted.TLabel")
            self.btn_cancel.configure(state="disabled", text="Cancel")
            self.btn_go.configure(text=f"Schedule {POWER_ACTIONS[self.action.get()][1].lower()}")
            return
        left = self.target - time.time()
        if left <= 0:
            self.status.configure(text=f"{noun} now...", style="CardWarn.TLabel")
            self.app.settings.pop("shutdown_at", None)
            save_settings(self.app.settings)
            self._close_warning()
            self.target = None
            return
        self.status.configure(text=f"{noun} {fmt_when(self.target)} - {fmt_left(left)} left",
                              style="CardGood.TLabel")
        self.btn_cancel.configure(state="normal", text=f"Cancel {noun.lower()}")
        self.btn_go.configure(text="Reschedule")
        if left <= 60:
            self._show_warning(left)
        self._tick = self.after(1000, self._refresh_status)

    # ---- the last-minute warning ---------------------------------------------------
    def _show_warning(self, left):
        """A small always-on-top window for the last minute: Postpone 10 minutes, or Cancel."""
        verb, noun, what = POWER_ACTIONS[self.scheduled_action]
        text = f"Your PC will {verb} in {int(left)} seconds"
        w = self._warn_win
        if w is not None and w.winfo_exists():
            w._head.configure(text=text)
            return
        c, px = self.app.c, self.app.px
        w = self._warn_win = tk.Toplevel(self.app)
        w.title("PRO Driver Updater")
        w.attributes("-topmost", True)
        w.resizable(False, False)
        w.configure(bg=c["surface"])
        w.protocol("WM_DELETE_WINDOW", self._close_warning)
        body = ttk.Frame(w, style="Card.TFrame", padding=(px(24), px(20)))
        body.pack(fill="both", expand=True)
        w._head = ttk.Label(body, text=text, style="CardText.TLabel", font=(HEAD, 13, "bold"))
        w._head.pack(anchor="w")
        ttk.Label(body, text=f"Scheduled in Auto shutdown. Windows {what}.", style="CardMuted.TLabel").pack(
            anchor="w", pady=(px(4), px(16)))
        row = ttk.Frame(body, style="Card.TFrame")
        row.pack(anchor="e")
        GradientButton(row, text="Postpone 10 min", style="Accent.TButton", command=self._postpone).pack(side="left")
        GradientButton(row, text=f"Cancel {noun.lower()}", command=self.cancel).pack(side="left", padx=(px(8), 0))
        w.update_idletasks()
        x = (w.winfo_screenwidth() - w.winfo_reqwidth()) // 2
        y = (w.winfo_screenheight() - w.winfo_reqheight()) // 3
        w.geometry(f"+{x}+{y}")
        set_titlebar_dark(w, self.app.theme == "dark")     # match the app, not a white bar
        try:
            w.bell()
        except tk.TclError:
            pass

    def _close_warning(self):
        w, self._warn_win = self._warn_win, None
        if w is not None:
            try:
                w.destroy()
            except tk.TclError:
                pass

    def _postpone(self):
        if self.target:
            self._schedule(self.scheduled_action, max(60, self.target - time.time()) + 600)


# --------------------------------------------------------------------------
# System monitor (backend): live CPU, memory, disk and per-process numbers read
# straight from Windows (no extra packages). Every reader is cheap enough to run
# on the UI thread once a second; the slow hardware summary runs in a thread.
# --------------------------------------------------------------------------
from ctypes import wintypes as _wt


class _FILETIME(ctypes.Structure):
    _fields_ = [("lo", _wt.DWORD), ("hi", _wt.DWORD)]

    def value(self):
        return (self.hi << 32) | self.lo


class _MEMSTATEX(ctypes.Structure):
    _fields_ = [("dwLength", _wt.DWORD), ("dwMemoryLoad", _wt.DWORD),
                ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]


class _SPPI(ctypes.Structure):          # SYSTEM_PROCESSOR_PERFORMANCE_INFORMATION
    _fields_ = [("IdleTime", ctypes.c_longlong), ("KernelTime", ctypes.c_longlong),
                ("UserTime", ctypes.c_longlong), ("DpcTime", ctypes.c_longlong),
                ("InterruptTime", ctypes.c_longlong), ("InterruptCount", ctypes.c_ulong)]


class _USTR(ctypes.Structure):
    _fields_ = [("Length", ctypes.c_ushort), ("MaximumLength", ctypes.c_ushort),
                ("Buffer", ctypes.c_void_p)]


class _SPI(ctypes.Structure):           # SYSTEM_PROCESS_INFORMATION (leading part)
    _fields_ = [("NextEntryOffset", ctypes.c_ulong), ("NumberOfThreads", ctypes.c_ulong),
                ("WorkingSetPrivateSize", ctypes.c_longlong), ("HardFaultCount", ctypes.c_ulong),
                ("NumberOfThreadsHighWatermark", ctypes.c_ulong), ("CycleTime", ctypes.c_ulonglong),
                ("CreateTime", ctypes.c_longlong), ("UserTime", ctypes.c_longlong),
                ("KernelTime", ctypes.c_longlong), ("ImageName", _USTR),
                ("BasePriority", ctypes.c_long), ("UniqueProcessId", ctypes.c_void_p),
                ("InheritedFromUniqueProcessId", ctypes.c_void_p), ("HandleCount", ctypes.c_ulong),
                ("SessionId", ctypes.c_ulong), ("UniqueProcessKey", ctypes.c_void_p),
                ("PeakVirtualSize", ctypes.c_size_t), ("VirtualSize", ctypes.c_size_t),
                ("PageFaultCount", ctypes.c_ulong), ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t)]


_STATUS_INFO_LENGTH_MISMATCH = 0xC0000004


def _ntquery(cls, size_hint):
    """NtQuerySystemInformation into a buffer that grows until it fits. Returns the buffer."""
    nt = ctypes.windll.ntdll
    size = size_hint
    for _ in range(8):
        buf = ctypes.create_string_buffer(size)
        need = ctypes.c_ulong(0)
        st = nt.NtQuerySystemInformation(cls, buf, size, ctypes.byref(need)) & 0xFFFFFFFF
        if st == 0:
            return buf
        if st != _STATUS_INFO_LENGTH_MISMATCH:
            raise OSError(f"NtQuerySystemInformation({cls}) failed: {st:#x}")
        size = max(size * 2, need.value + 65536)
    raise OSError("NtQuerySystemInformation: buffer kept growing")


def cpu_times():
    """(idle, busy) 100-ns totals across all CPUs, for usage = busy delta / total delta."""
    idle, kern, user = _FILETIME(), _FILETIME(), _FILETIME()
    ctypes.windll.kernel32.GetSystemTimes(ctypes.byref(idle), ctypes.byref(kern), ctypes.byref(user))
    i = idle.value()
    return i, kern.value() + user.value() - i         # kernel time includes idle time


def core_times():
    """Per logical processor [(idle, busy)] (processor group 0, i.e. up to 64 threads)."""
    n = max(1, os.cpu_count() or 1)
    sz = ctypes.sizeof(_SPPI)
    buf = _ntquery(8, sz * n)
    arr = (_SPPI * (len(buf) // sz)).from_buffer_copy(buf.raw[:sz * (len(buf) // sz)])
    out = []
    for k in range(min(n, len(arr))):
        p = arr[k]
        out.append((p.IdleTime, p.KernelTime + p.UserTime - p.IdleTime))
    return out


def memory_status():
    """dict(total, avail, used, pct) in bytes, plus committed / commit limit."""
    m = _MEMSTATEX()
    m.dwLength = ctypes.sizeof(_MEMSTATEX)
    ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m))
    used = m.ullTotalPhys - m.ullAvailPhys
    return {"total": m.ullTotalPhys, "avail": m.ullAvailPhys, "used": used,
            "pct": 100.0 * used / m.ullTotalPhys if m.ullTotalPhys else 0.0,
            "commit": m.ullTotalPageFile - m.ullAvailPageFile, "commit_limit": m.ullTotalPageFile}


def process_snapshot():
    """All processes in one system call: {pid: (name, cpu_100ns, private_bytes, threads, handles)}."""
    buf = _ntquery(5, 1 << 20)
    base = ctypes.addressof(buf)
    end = base + len(buf)
    out, off = {}, 0
    while True:
        addr = base + off
        if addr + ctypes.sizeof(_SPI) > end:
            break
        p = _SPI.from_address(addr)
        pid = p.UniqueProcessId or 0
        if p.ImageName.Buffer and p.ImageName.Length:
            name = ctypes.wstring_at(p.ImageName.Buffer, p.ImageName.Length // 2)
        else:
            name = "System Idle Process" if pid == 0 else "?"
        out[pid] = (name, p.UserTime + p.KernelTime, p.WorkingSetPrivateSize,
                    p.NumberOfThreads, p.HandleCount)
        if not p.NextEntryOffset:
            break
        off += p.NextEntryOffset
    return out


def uptime_seconds():
    k = ctypes.windll.kernel32
    k.GetTickCount64.restype = ctypes.c_ulonglong
    return k.GetTickCount64() / 1000.0


def disk_level(pct):
    """'good' / 'warn' / 'bad' for how full a drive is."""
    return "good" if pct < 70 else "warn" if pct < 90 else "bad"


def fmt_bytes(n, digits=1):
    n = float(n or 0)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.0f} {unit}" if unit in ("B", "KB") else f"{n:.{digits}f} {unit}"
        n /= 1024.0


def fmt_uptime(secs):
    secs = int(secs)
    d, rem = divmod(secs, 86400)
    h, rem = divmod(rem, 3600)
    m, s_ = divmod(rem, 60)
    return f"{d}d {h:02d}:{m:02d}:{s_:02d}" if d else f"{h}:{m:02d}:{s_:02d}"


_MEM_TYPES = {20: "DDR", 21: "DDR2", 24: "DDR3", 26: "DDR4", 30: "LPDDR4", 34: "DDR5", 35: "LPDDR5"}


def read_system_specs():
    """Hardware summary from CIM (one PowerShell call, a few seconds): CPU, GPU, RAM modules,
    OS, model, and each drive letter's physical disk type. Returns a dict (keys may be missing)."""
    ps = (
        "[Console]::OutputEncoding=[Text.Encoding]::UTF8; $ErrorActionPreference='SilentlyContinue'; "
        "$c=Get-CimInstance Win32_Processor | Select-Object -First 1 Name,NumberOfCores,"
        "NumberOfLogicalProcessors,MaxClockSpeed; "
        "$g=@(Get-CimInstance Win32_VideoController | Where-Object { $_.Name } | ForEach-Object { $_.Name }); "
        "$m=@(Get-CimInstance Win32_PhysicalMemory | Select-Object Capacity,Speed,ConfiguredClockSpeed,"
        "SMBIOSMemoryType); "
        "$o=Get-CimInstance Win32_OperatingSystem | Select-Object -First 1 Caption,BuildNumber; "
        "$s=Get-CimInstance Win32_ComputerSystem | Select-Object -First 1 Manufacturer,Model; "
        "$d=@(); foreach($p in Get-Partition | Where-Object { $_.DriveLetter }) { "
        "$k=Get-PhysicalDisk | Where-Object { $_.DeviceId -eq [string]$p.DiskNumber } | Select-Object -First 1; "
        "if($k){ $d+=[pscustomobject]@{L=[string]$p.DriveLetter; T=[string]$k.MediaType; "
        "B=[string]$k.BusType; N=[string]$k.FriendlyName} } }; "
        "[pscustomobject]@{cpu=$c; gpu=$g; mem=$m; os=$o; sys=$s; disks=$d} | ConvertTo-Json -Depth 4 -Compress"
    )
    proc = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                           "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", creationflags=CREATE_NO_WINDOW, timeout=90)
    raw = json.loads((proc.stdout or "").strip() or "{}")

    def lst(v):
        return v if isinstance(v, list) else [] if v is None else [v]

    specs = {}
    cpu = raw.get("cpu") or {}
    if cpu.get("Name"):
        specs["cpu"] = tidy_cpu_name(cpu["Name"])
    specs["cores"] = cpu.get("NumberOfCores")
    specs["threads"] = cpu.get("NumberOfLogicalProcessors") or os.cpu_count()
    if cpu.get("MaxClockSpeed"):
        specs["base_ghz"] = cpu["MaxClockSpeed"] / 1000.0
    specs["gpus"] = [g for g in lst(raw.get("gpu")) if g]
    mods = [m for m in lst(raw.get("mem")) if m]
    if mods:
        speed = max((m.get("ConfiguredClockSpeed") or m.get("Speed") or 0) for m in mods)
        kind = _MEM_TYPES.get(mods[0].get("SMBIOSMemoryType") or 0, "")
        specs["ram_desc"] = " ".join(x for x in (
            kind, f"{speed} MT/s" if speed else "", f"{len(mods)} module{'s' if len(mods) != 1 else ''}") if x)
    o = raw.get("os") or {}
    if o.get("Caption"):
        specs["os"] = str(o["Caption"]).replace("Microsoft ", "").strip()
        specs["build"] = str(o.get("BuildNumber") or "")
    s = raw.get("sys") or {}
    model = " ".join(x for x in (s.get("Manufacturer"), s.get("Model")) if x and "o.e.m" not in x.lower()
                     and "default string" not in x.lower() and "system product" not in x.lower())
    if model:
        specs["model"] = model
    kinds = {}
    for d in lst(raw.get("disks")):
        letter = (d.get("L") or "").strip().upper()
        if not letter:
            continue
        media, bus = (d.get("T") or "").upper(), (d.get("B") or "").upper()
        if bus == "NVME":
            kind = "NVMe SSD"
        elif media in ("SSD", "4"):
            kind = "SSD"
        elif media in ("HDD", "3"):
            kind = "HDD"
        elif bus == "USB":
            kind = "USB"
        else:
            kind = ""
        kinds[letter + ":"] = {"kind": kind, "model": (d.get("N") or "").strip()}
    specs["disks"] = kinds
    return specs


class _PDH_ITEM(ctypes.Structure):     # PDH_FMT_COUNTERVALUE_ITEM_W with a double value
    _fields_ = [("szName", ctypes.c_wchar_p), ("CStatus", _wt.DWORD), ("doubleValue", ctypes.c_double)]


class LiveCounters:
    """Windows performance counters (PDH) for rates Task Manager also shows: disk read/write,
    network down/up and page file use. Wildcard counters are summed. Values are None until
    the second collect (rates need two samples) or when a counter is missing."""

    PATHS = {"disk_read": r"\PhysicalDisk(_Total)\Disk Read Bytes/sec",
             "disk_write": r"\PhysicalDisk(_Total)\Disk Write Bytes/sec",
             "net_down": r"\Network Interface(*)\Bytes Received/sec",
             "net_up": r"\Network Interface(*)\Bytes Sent/sec",
             "swap": r"\Paging File(_Total)\% Usage"}
    PDH_FMT_DOUBLE = 0x00000200
    PDH_MORE_DATA = 0x800007D2

    def __init__(self):
        self.pdh = pdh = ctypes.WinDLL("pdh")
        H, P = ctypes.c_void_p, ctypes.POINTER
        pdh.PdhOpenQueryW.argtypes = [ctypes.c_wchar_p, ctypes.c_size_t, P(H)]
        pdh.PdhAddEnglishCounterW.argtypes = [H, ctypes.c_wchar_p, ctypes.c_size_t, P(H)]
        pdh.PdhCollectQueryData.argtypes = [H]
        pdh.PdhGetFormattedCounterArrayW.argtypes = [H, _wt.DWORD, P(_wt.DWORD), P(_wt.DWORD), ctypes.c_void_p]
        pdh.PdhCloseQuery.argtypes = [H]
        for f in (pdh.PdhOpenQueryW, pdh.PdhAddEnglishCounterW, pdh.PdhCollectQueryData,
                  pdh.PdhGetFormattedCounterArrayW, pdh.PdhCloseQuery):
            f.restype = _wt.DWORD
        self.query = ctypes.c_void_p()
        self.counters = {}
        self.collected = 0
        if self.pdh.PdhOpenQueryW(None, 0, ctypes.byref(self.query)) != 0:
            self.query = None
            return
        for key, path in self.PATHS.items():
            h = ctypes.c_void_p()
            if self.pdh.PdhAddEnglishCounterW(self.query, path, 0, ctypes.byref(h)) == 0:
                self.counters[key] = h

    def collect(self):
        """Take a sample; returns {key: value or None}."""
        out: "dict[str, float | None]" = {k: None for k in self.PATHS}
        if not self.query:
            return out
        if self.pdh.PdhCollectQueryData(self.query) != 0:
            return out
        self.collected += 1
        if self.collected < 2:
            return out
        for key, h in self.counters.items():
            size, count = _wt.DWORD(0), _wt.DWORD(0)
            rc = self.pdh.PdhGetFormattedCounterArrayW(h, self.PDH_FMT_DOUBLE, ctypes.byref(size),
                                                       ctypes.byref(count), None) & 0xFFFFFFFF
            if rc != self.PDH_MORE_DATA or not size.value:
                continue
            buf = ctypes.create_string_buffer(size.value)
            if self.pdh.PdhGetFormattedCounterArrayW(h, self.PDH_FMT_DOUBLE, ctypes.byref(size),
                                                     ctypes.byref(count), buf) != 0:
                continue
            items = ctypes.cast(buf, ctypes.POINTER(_PDH_ITEM))
            vals = [items[i].doubleValue for i in range(count.value) if items[i].CStatus in (0, 1)]
            if vals:
                out[key] = max(0.0, sum(vals))
        return out

    def close(self):
        if self.query:
            self.pdh.PdhCloseQuery(self.query)
            self.query = None


def display_refresh_hz():
    """The main screen's refresh rate (Hz), or 0 when Windows doesn't say."""
    try:
        u, g = ctypes.WinDLL("user32"), ctypes.WinDLL("gdi32")
        u.GetDC.restype = ctypes.c_void_p
        u.GetDC.argtypes = [ctypes.c_void_p]
        u.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        g.GetDeviceCaps.argtypes = [ctypes.c_void_p, ctypes.c_int]
        hdc = u.GetDC(None)
        try:
            hz = g.GetDeviceCaps(hdc, 116)          # VREFRESH
        finally:
            u.ReleaseDC(0, hdc)
        return hz if hz > 1 else 0
    except Exception:
        return 0


def local_ip():
    """This PC's LAN address. A UDP 'connect' only picks a route; nothing is sent."""
    import socket
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sk:
            sk.connect(("10.254.254.254", 1))
            return sk.getsockname()[0]
    except OSError:
        return ""


def fmt_rate(bps):
    if bps is None:
        return "…"
    return fmt_bytes(bps) + "/s" if bps >= 1024 else f"{bps:.0f} B/s"


class ProcessTracker:
    """Turns successive process snapshots into CPU % per program (grouped by .exe name,
    like Task Manager's app groups), with a short history per program for the graphs."""

    HISTORY = 60

    def __init__(self, ncpu=None):
        self.ncpu = max(1, ncpu or os.cpu_count() or 1)
        self.prev: "dict | None" = None                # {pid: (name, cpu_time)}
        self.prev_t: "float" = 0.0
        self.hist = {}                  # name -> list of cpu %
        self.ema = {}                   # name -> smoothed cpu % (keeps the ranking steady)
        self.now = {}                   # name -> dict(cpu, mem, count)
        self.totals = (0, 0, 0)         # processes, threads, handles

    def update(self, snap=None, t=None):
        snap = process_snapshot() if snap is None else snap
        t = time.perf_counter() if t is None else t
        groups = {}
        nthreads = nhandles = 0
        for pid, (name, cpu, mem, thr, hnd) in snap.items():
            nthreads += thr
            nhandles += hnd
            if pid == 0:
                continue
            g = groups.setdefault(name, {"cpu": 0.0, "mem": 0, "count": 0})
            g["mem"] += mem
            g["count"] += 1
            if self.prev is not None:
                old = self.prev.get(pid)
                if old and old[0] == name:              # same process (PID not reused)
                    g["cpu"] += max(0, cpu - old[1])
        self.totals = (max(0, len(snap) - 1), nthreads, nhandles)
        if self.prev is not None and t > self.prev_t:
            wall = (t - self.prev_t) * 1e7 * self.ncpu          # 100-ns units, all CPUs
            for g in groups.values():
                g["cpu"] = min(100.0, 100.0 * g["cpu"] / wall)
        else:
            for g in groups.values():
                g["cpu"] = 0.0
        self.prev = {pid: (v[0], v[1]) for pid, v in snap.items()}
        self.prev_t = t
        self.now = groups
        for name, g in groups.items():
            h = self.hist.setdefault(name, [])
            h.append(g["cpu"])
            del h[:-self.HISTORY]
            self.ema[name] = 0.5 * self.ema.get(name, g["cpu"]) + 0.5 * g["cpu"]
        for name in list(self.hist):
            if name not in groups:
                self.hist.pop(name, None)
                self.ema.pop(name, None)

    def top(self, n=3):
        """The n busiest programs: [(name, cpu, mem, count, history)]."""
        names = sorted(self.now, key=lambda k: (-self.ema.get(k, 0), -self.now[k]["mem"]))[:n]
        return [(k, self.now[k]["cpu"], self.now[k]["mem"], self.now[k]["count"], self.hist.get(k, []))
                for k in names]


def usage_from(prev, cur):
    """CPU % from two (idle, busy) samples."""
    di, db = cur[0] - prev[0], cur[1] - prev[1]
    tot = di + db
    return max(0.0, min(100.0, 100.0 * db / tot)) if tot > 0 else 0.0


class LiveGraph(tk.Canvas):
    """Scrolling 0-100 % line graph with a soft fill, like Task Manager's performance charts."""

    def __init__(self, parent, app, points=60, height=120, colour="accent", grid=True, label=True):
        super().__init__(parent, height=height, highlightthickness=0, bd=0)
        self.app, self.points, self.colour, self.show_grid, self.label = app, points, colour, grid, label
        self.data = []
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_data(self, values):
        self.data = list(values)[-self.points:]
        self.redraw()

    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.app.px
        self.delete("all")
        bg = c["surface"]
        self.configure(bg=bg)
        w, h = self.winfo_width(), self.winfo_height()
        if w < 10 or h < 10:
            return
        col = c.get(self.colour, self.colour)
        pad = 1
        x0, y0, x1, y1 = pad, pad, w - pad - 1, h - pad - 1
        round_rect(self, x0, y0, x1, y1, px(10), fill=blend(bg, c["surface2"], 0.55),
                   outline=blend(bg, c["border"], 0.9))
        if self.show_grid:
            gc = blend(bg, c["border"], 0.55)
            for k in range(1, 4):
                y = y0 + (y1 - y0) * k / 4
                self.create_line(x0 + 1, y, x1 - 1, y, fill=gc, dash=(2, 3))
            for k in range(1, 6):
                x = x0 + (x1 - x0) * k / 6
                self.create_line(x, y0 + 1, x, y1 - 1, fill=gc, dash=(2, 3))
        if self.label:
            self.create_text(x1 - px(6), y0 + px(4), text="100%", anchor="ne", fill=c["muted"],
                             font=(FONT, 7))
            self.create_text(x0 + px(6), y1 - px(4), text="60 seconds", anchor="sw", fill=c["muted"],
                             font=(FONT, 7))
        if len(self.data) < 2:
            return
        step = (x1 - x0) / (self.points - 1)
        start = x1 - step * (len(self.data) - 1)
        pts = []
        for k, v in enumerate(self.data):
            v = max(0.0, min(100.0, v))
            pts += [start + step * k, y1 - (y1 - y0 - 2) * v / 100.0]
        self.create_polygon([start, y1] + pts + [x1, y1], fill=blend(bg, col, 0.22), outline="")
        self.create_line(pts, fill=col, width=max(1, px(2)), smooth=False)


class CoreGrid(tk.Canvas):
    """One small tile per logical processor: a fill that rises with its usage and its %.
    Tiles above the 'active' threshold are tinted with the accent colour."""

    ACTIVE = 5.0

    def __init__(self, parent, app):
        super().__init__(parent, height=app.px(60), highlightthickness=0, bd=0)
        self.app = app
        self.values = []
        self._rows = 0
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_values(self, values):
        self.values = list(values)
        self.redraw()

    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.app.px
        self.delete("all")
        bg = c["surface"]
        self.configure(bg=bg)
        w = self.winfo_width()
        n = len(self.values)
        if w < 20 or not n:
            return
        gap = px(5)
        tile_w_min = px(44)
        cols = max(1, min(n, (w + gap) // (tile_w_min + gap)))
        rows = math.ceil(n / cols)
        tile_w = (w - gap * (cols - 1)) / cols
        tile_h = px(30)
        need = int(rows * tile_h + (rows - 1) * gap) + 1
        if rows != self._rows:
            self._rows = rows
            self.configure(height=need)
        for k, v in enumerate(self.values):
            r, col_i = divmod(k, cols)
            x0 = col_i * (tile_w + gap)
            y0 = r * (tile_h + gap)
            x1, y1 = x0 + tile_w, y0 + tile_h
            active = v >= self.ACTIVE
            base = blend(bg, c["surface2"], 0.9)
            round_rect(self, x0, y0, x1, y1, px(5), fill=base, outline="")
            if v > 0.5:
                fh = max(px(2), (tile_h - 2) * min(100.0, v) / 100.0)
                fill = blend(base, c["accent"] if active else c["muted"], 0.45 if active else 0.18)
                round_rect(self, x0, y1 - fh, x1, y1, px(4), fill=fill, outline="")
            self.create_text(x0 + px(5), y0 + px(2), text=str(k), anchor="nw",
                             fill=c["muted"], font=(FONT, 7))
            self.create_text(x1 - px(6), y1 - px(3), text=f"{v:.0f}%", anchor="se",
                             fill=c["text"] if active else c["muted"],
                             font=(FONT, 9, "bold") if active else (FONT, 9))


class DiskList(tk.Canvas):
    """Each drive: letter, name/type, a usage bar coloured by how full it is, and used/free."""

    def __init__(self, parent, app):
        super().__init__(parent, highlightthickness=0, bd=0, height=app.px(120))
        self.app = app
        self.drives, self.kinds = [], {}
        self.bind("<Configure>", lambda _e: self.redraw())
        self.bind("<MouseWheel>", self._wheel)

    def _wheel(self, e):
        if self.bbox("all") and self.bbox("all")[3] > self.winfo_height():
            self.yview_scroll(-1 if e.delta > 0 else 1, "units")

    def set_drives(self, drives, kinds=None):
        self.drives = drives
        if kinds is not None:
            self.kinds = kinds
        self.redraw()

    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.app.px
        self.delete("all")
        bg = c["surface"]
        self.configure(bg=bg, yscrollincrement=px(20))
        w = self.winfo_width()
        if w < 40:
            return
        if not self.drives:
            self.create_text(0, px(8), text="No drives found.", anchor="nw", fill=c["muted"],
                             font=(FONT, 10))
            return
        cols = 2 if w >= px(500) and len(self.drives) > 1 else 1
        gap = px(28)
        cw = (w - gap * (cols - 1)) / cols
        row_h = px(56)
        for i, d in enumerate(self.drives):
            r, k = divmod(i, cols)
            x, y = k * (cw + gap), r * row_h
            right = x + cw
            info = self.kinds.get(d["letter"], {})
            kind = info.get("kind") or ("Removable" if d["removable"] else "")
            level = disk_level(d["pct"])
            col = c[level]
            name = d["label"] or ("Local Disk" if not d["removable"] else "Removable Disk")
            round_rect(self, x, y + px(4), x + px(38), y + px(40), px(9), fill=blend(bg, col, 0.16), outline="")
            self.create_text(x + px(19), y + px(22), text=d["letter"], fill=col, font=(HEAD, 10, "bold"))
            tx = x + px(50)
            pct = self.create_text(right, y + px(3), anchor="ne", fill=col, font=(FONT, 10, "bold"),
                                   text=f"{d['pct']:.0f}%")
            t = self.create_text(tx, y + px(3), anchor="nw", fill=c["text"], font=(FONT, 10, "bold"),
                                 text=name)
            if kind:
                kx = self.bbox(t)[2] + px(8)
                pill = self.create_text(kx + px(7), y + px(5), anchor="nw", fill=c["muted"],
                                        font=(FONT, 7, "bold"), text=kind.upper())
                bb = self.bbox(pill)
                if bb[2] + px(7) < self.bbox(pct)[0] - px(6):
                    round_rect(self, bb[0] - px(7), bb[1] - px(2), bb[2] + px(7), bb[3] + px(2), px(6),
                               fill=blend(bg, c["surface2"], 1.0), outline="")
                    self.tag_raise(pill)
                else:
                    self.delete(pill)
            by = y + px(25)
            round_rect(self, tx, by, right, by + px(8), px(4), fill=blend(bg, c["surface2"], 0.95), outline="")
            fw = tx + (right - tx) * min(100.0, d["pct"]) / 100.0
            if fw > tx + px(4):
                round_rect(self, tx, by, fw, by + px(8), px(4), fill=col, outline="")
            self.create_text(tx, by + px(12), anchor="nw", fill=c["muted"], font=(FONT, 8),
                             text=f"{fmt_bytes(d['used'])} used · {fmt_bytes(d['free'])} free "
                                  f"of {fmt_bytes(d['total'])}")
        rows = math.ceil(len(self.drives) / cols)
        self.configure(scrollregion=(0, 0, w, rows * row_h))


class MonitorTab(ttk.Frame):
    """Live system status: hardware summary, CPU (total + per core), memory, every drive's
    space, and the three busiest programs - each with a rolling 60-second graph.
    Samples once a second, only while this page is on screen."""

    INTERVAL_MS = 1000

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(10), 0, 0))
        self.app = app
        self._job = None
        self._visible = False
        self._specs = {}
        self._specs_loading = False
        self._prev_cpu = None
        self._prev_cores = None
        self.cpu_hist, self.mem_hist = [], []
        self.procs = ProcessTracker()
        self._disk_tick = 0
        self.counters = None
        self._ip = ""
        self._hz = 0
        self._sensors = {}

        # ---- PC specs strip ----
        scard, sin = self._card(self, padding=(px(18), px(12)))
        scard.pack(fill="x")
        sin.columnconfigure(tuple(range(6)), weight=1, uniform="spec")
        self.spec_vals = {}
        for i, (key, cap) in enumerate((("cpu", "PROCESSOR"), ("ram", "MEMORY"), ("gpu", "GRAPHICS"),
                                        ("disk", "STORAGE"), ("os", "SYSTEM"), ("net", "NETWORK"))):
            cell = ttk.Frame(sin, style="Card.TFrame")
            cell.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else px(12), 0))
            ttk.Label(cell, text=cap, style="CardCap.TLabel").pack(anchor="w")
            v = ttk.Label(cell, text="…", style="CardText.TLabel", font=(FONT, 10, "bold"),
                          wraplength=px(175), justify="left")
            v.pack(anchor="w", pady=(px(2), 0))
            s = ttk.Label(cell, text="", style="CardMuted.TLabel", font=(FONT, 9),
                          wraplength=px(175), justify="left")
            s.pack(anchor="w")
            cell.bind("<Configure>", lambda e, a=v, b=s: (a.configure(wraplength=max(40, e.width - 4)),
                                                          b.configure(wraplength=max(40, e.width - 4))))
            self.spec_vals[key] = (v, s)

        # ---- 2 x 2 grid of live cards ----
        grid = ttk.Frame(self, style="App.TFrame")
        grid.pack(fill="both", expand=True, pady=(px(12), 0))
        grid.columnconfigure(0, weight=3, uniform="mon")
        grid.columnconfigure(1, weight=2, uniform="mon")
        grid.rowconfigure(0, weight=1)
        grid.rowconfigure(1, weight=1)

        # CPU
        ccard, cin = self._card(grid)
        ccard.grid(row=0, column=0, sticky="nsew", padx=(0, px(6)), pady=(0, px(6)))
        self.cpu_pct, self.cpu_sub = self._header(cin, "CPU")
        self.cpu_graph = LiveGraph(cin, app, height=px(90))
        self.cpu_graph.pack(fill="both", expand=True, pady=(px(8), px(8)))
        self.cpu_cores_lbl = ttk.Label(cin, text="", style="CardMuted.TLabel", font=(FONT, 9))
        self.cpu_cores_lbl.pack(anchor="w", pady=(0, px(4)))
        self.core_grid = CoreGrid(cin, app)
        self.core_grid.pack(fill="x")

        # Memory
        mcard, min_ = self._card(grid)
        mcard.grid(row=0, column=1, sticky="nsew", padx=(px(6), 0), pady=(0, px(6)))
        self.mem_pct, self.mem_sub = self._header(min_, "MEMORY")
        self.mem_graph = LiveGraph(min_, app, height=px(90), colour="good")
        self.mem_graph.pack(fill="both", expand=True, pady=(px(8), px(8)))
        mrow = ttk.Frame(min_, style="Card.TFrame")
        mrow.pack(fill="x")
        self.mem_vals = {}
        for i, (key, cap) in enumerate((("used", "IN USE"), ("free", "AVAILABLE"), ("swap", "SWAP"),
                                        ("total", "TOTAL"))):
            mrow.columnconfigure(i, weight=1, uniform="mem")
            cell = ttk.Frame(mrow, style="Card.TFrame")
            cell.grid(row=0, column=i, sticky="w")
            ttk.Label(cell, text=cap, style="CardCap.TLabel").pack(anchor="w")
            v = ttk.Label(cell, text="-", style="CardText.TLabel", font=(HEAD, 11, "bold"))
            v.pack(anchor="w")
            self.mem_vals[key] = v

        # Disks
        dcard, din = self._card(grid)
        dcard.grid(row=1, column=0, sticky="nsew", padx=(0, px(6)), pady=(px(6), 0))
        self.disk_title, self.disk_sub = self._header(din, "DRIVES", big=False)
        legend = ttk.Frame(din, style="Card.TFrame")
        legend.pack(anchor="w", pady=(px(2), px(8)))
        legend.pack_configure(fill="x")
        self.legend = tk.Canvas(legend, height=px(14), width=px(380), highlightthickness=0, bd=0)
        self.legend.pack(side="left")
        self.disk_io = ttk.Label(legend, text="", style="CardMuted.TLabel", font=(FONT, 9))
        self.disk_io.pack(side="right")
        self.disk_list = DiskList(din, app)
        self.disk_list.pack(fill="both", expand=True)

        # Processes
        pcard, pin = self._card(grid)
        pcard.grid(row=1, column=1, sticky="nsew", padx=(px(6), 0), pady=(px(6), 0))
        self.proc_title, self.proc_sub = self._header(pin, "PROCESSES", big=False)
        self.proc_rows = []
        prow_wrap = ttk.Frame(pin, style="Card.TFrame")
        prow_wrap.pack(fill="both", expand=True, pady=(px(6), 0))
        colours = ("accent", "warn", "good")
        prow_wrap.columnconfigure(0, weight=1)
        for k in range(3):
            prow_wrap.rowconfigure(k, weight=1, uniform="proc")
            row = ttk.Frame(prow_wrap, style="Card.TFrame")
            row.grid(row=k, column=0, sticky="nsew", pady=(0 if k == 0 else px(8), 0))
            row.columnconfigure(1, weight=1)
            row.rowconfigure(1, weight=1)
            name = ttk.Label(row, text="—", style="CardText.TLabel", font=(FONT, 10, "bold"))
            name.grid(row=0, column=0, sticky="w")
            count = ttk.Label(row, text="", style="CardMuted.TLabel", font=(FONT, 8))
            count.grid(row=0, column=1, sticky="w", padx=(px(8), 0))
            stats = ttk.Label(row, text="", style="CardText.TLabel", font=(FONT, 9, "bold"))
            stats.grid(row=0, column=2, sticky="e")
            g = LiveGraph(row, app, height=px(30), colour=colours[k], grid=False, label=False)
            g.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=(px(3), 0))
            self.proc_rows.append((name, stats, count, g))

        self.bind("<Map>", lambda _e: self._on_visible(True), add="+")
        self.bind("<Unmap>", lambda _e: self._on_visible(False), add="+")

    # ---- small builders -----------------------------------------------------------
    def _card(self, parent, padding=None):
        px = self.app.px
        card = tk.Frame(parent, highlightthickness=1, bd=0)
        self.app._cards.append(card)
        inner = ttk.Frame(card, style="Card.TFrame", padding=padding or (px(18), px(14)))
        inner.pack(fill="both", expand=True)
        return card, inner

    def _header(self, parent, caption, big=True):
        px = self.app.px
        row = ttk.Frame(parent, style="Card.TFrame")
        row.pack(fill="x")
        ttk.Label(row, text=caption, style="CardCap.TLabel").pack(side="left", anchor="s")
        sub = ttk.Label(row, text="", style="CardMuted.TLabel", font=(FONT, 9))
        sub.pack(side="left", anchor="s", padx=(px(10), 0))
        val = ttk.Label(row, text="", style="CardText.TLabel",
                        font=(HEAD, 16 if big else 10, "bold"))
        val.pack(side="right")
        return val, sub

    # ---- lifecycle -----------------------------------------------------------------
    def _on_visible(self, shown):
        if shown and not self._visible:
            self._visible = True
            if not self._specs and not self._specs_loading:
                self._load_specs()
            self._prev_cpu = self._prev_cores = None
            self.cpu_hist, self.mem_hist = [], []
            self.procs = ProcessTracker()
            self._disk_tick = 0
            try:
                self.counters = LiveCounters()
            except Exception:
                self.counters = None
            self._ip = local_ip()
            self._hz = display_refresh_hz()
            w = getattr(self.app, "alerts", None)
            if w is not None:
                w.fast_sensors = True
                w._sensor_at = 0.0                       # read temperatures right away
            self._sample()
        elif not shown and self._visible:
            self._visible = False
            w = getattr(self.app, "alerts", None)
            if w is not None:
                w.fast_sensors = False
            if self._job:
                self.after_cancel(self._job)
                self._job = None
            if self.counters:
                self.counters.close()
                self.counters = None

    def _load_specs(self):
        self._specs_loading = True

        def work():
            try:
                specs = read_system_specs()
            except Exception as exc:                     # specs are a nice-to-have
                specs = {"error": str(exc)}
            self.app.ui(lambda: self._specs_ready(specs))

        threading.Thread(target=work, daemon=True).start()

    def _specs_ready(self, specs):
        self._specs_loading = False
        self._specs = specs
        self._show_specs()
        self.disk_list.set_drives(self.disk_list.drives, specs.get("disks", {}))

    def _show_specs(self):
        s = self._specs
        mem = memory_status()
        threads = s.get("threads") or os.cpu_count()
        cores = s.get("cores")
        cpu_sub = " · ".join(x for x in (
            f"{cores} cores" if cores else "", f"{threads} threads" if threads else "",
            f"{s['base_ghz']:.2f} GHz base" if s.get("base_ghz") else "") if x)
        drives = self.disk_list.drives or list_drives()
        total = sum(d["total"] for d in drives if not d["removable"])
        kinds = s.get("disks", {})
        kset = sorted({kinds.get(d["letter"], {}).get("kind", "") for d in drives} - {""})
        loading = "Reading hardware details…" if self._specs_loading else ""
        vals = {
            "cpu": (s.get("cpu") or platform_cpu_name() or "Unknown processor", cpu_sub or loading),
            "ram": (f"{fmt_bytes(mem['total'])} RAM", s.get("ram_desc", loading)),
            "gpu": ((s.get("gpus") or ["—" if not self._specs_loading else "…"])[0],
                    " · ".join(x for x in (self._gpu_live(), f"{self._hz} Hz display" if self._hz else "",
                                                " + ".join(s.get("gpus", [])[1:2])) if x)),
            "disk": (f"{fmt_bytes(total, 0)} across {len(drives)} drive{'s' if len(drives) != 1 else ''}",
                     " · ".join(kset)),
            "os": (s.get("os") or "Windows", " · ".join(x for x in (
                f"Build {s['build']}" if s.get("build") else "", s.get("model", ""),
                f"Up {fmt_uptime(uptime_seconds())}") if x)),
        }
        for key, (v, sub) in vals.items():
            self.spec_vals[key][0].configure(text=v)
            self.spec_vals[key][1].configure(text=sub)

    # ---- the 1-second tick ------------------------------------------------------------
    def _sample(self):
        self._job = None
        if not self._visible:
            return
        try:
            self._sample_once()
        except Exception as exc:
            self.cpu_sub.configure(text=f"Couldn't read: {exc}")
        self._job = self.after(self.INTERVAL_MS, self._sample)

    def _sample_once(self):
        # CPU total
        cur = cpu_times()
        if self._prev_cpu is not None:
            self.cpu_hist.append(usage_from(self._prev_cpu, cur))
            del self.cpu_hist[:-60]
        self._prev_cpu = cur
        cores = core_times()
        per_core = []
        if self._prev_cores is not None and len(self._prev_cores) == len(cores):
            per_core = [usage_from(a, b) for a, b in zip(self._prev_cores, cores)]
        self._prev_cores = cores
        now_cpu = self.cpu_hist[-1] if self.cpu_hist else 0.0
        self.cpu_pct.configure(text=f"{now_cpu:.0f}%")
        self.cpu_graph.set_data(self.cpu_hist)
        if per_core:
            active = sum(1 for v in per_core if v >= CoreGrid.ACTIVE)
            self.core_grid.set_values(per_core)
            t = self._sensors.get("cpu_temp")
            self.cpu_cores_lbl.configure(
                text=f"{active} of {len(per_core)} logical processors active (over {CoreGrid.ACTIVE:.0f}%)"
                     + (f"   ·   {t:.0f} °C" if t is not None else ""))
        elif not self.core_grid.values:
            self.core_grid.set_values([0.0] * len(cores))
            self.cpu_cores_lbl.configure(text=f"{len(cores)} logical processors")

        rates = self.counters.collect() if self.counters else {}

        # Memory
        m = memory_status()
        self.mem_hist.append(m["pct"])
        del self.mem_hist[:-60]
        self.mem_pct.configure(text=f"{m['pct']:.0f}%")
        self.mem_sub.configure(text=f"Committed {fmt_bytes(m['commit'])} / {fmt_bytes(m['commit_limit'])}")
        self.mem_graph.set_data(self.mem_hist)
        self.mem_vals["used"].configure(text=fmt_bytes(m["used"]))
        self.mem_vals["free"].configure(text=fmt_bytes(m["avail"]))
        self.mem_vals["total"].configure(text=fmt_bytes(m["total"]))
        sw = rates.get("swap")
        self.mem_vals["swap"].configure(text="…" if sw is None else f"{sw:.1f}%")

        # Network (live, in the spec strip) and disk activity (in the Drives card)
        nv, ns = self.spec_vals["net"]
        nv.configure(text=f"↓ {fmt_rate(rates.get('net_down'))}   ↑ {fmt_rate(rates.get('net_up'))}")
        ns.configure(text=self._ip or "Not connected")
        self.disk_io.configure(text=f"Read {fmt_rate(rates.get('disk_read'))}  ·  "
                                    f"Write {fmt_rate(rates.get('disk_write'))}")

        # Processes
        self.procs.update()
        nproc, nthr, nhnd = self.procs.totals
        self.cpu_sub.configure(text=f"{nproc:,} processes · {nthr:,} threads · "
                                    f"{nhnd:,} handles · up {fmt_uptime(uptime_seconds())}")
        self.proc_sub.configure(text="Busiest programs right now")
        top = self.procs.top(3)
        for k, (name_l, stats_l, count_l, g) in enumerate(self.proc_rows):
            if k < len(top) and len(self.cpu_hist):
                name, cpu, mem, count, hist = top[k]
                shown = name[:-4] if name.lower().endswith(".exe") else name
                if len(shown) > 28:
                    shown = shown[:27] + "…"
                name_l.configure(text=f"{k + 1}  {shown}")
                count_l.configure(text=f"{count} processes" if count > 1 else "")
                stats_l.configure(text=f"{cpu:.1f}% CPU  ·  {fmt_bytes(mem)}")
                g.set_data(hist)
            else:
                name_l.configure(text="Measuring…" if k == 0 else "")
                count_l.configure(text="")
                stats_l.configure(text="")
                g.set_data([])

        # Drives (every 5 s) and the spec strip's uptime
        if self._disk_tick % 5 == 0:
            drives = list_drives()
            self.disk_list.set_drives(drives)
            used = sum(d["used"] for d in drives)
            total = sum(d["total"] for d in drives)
            self.disk_sub.configure(text=f"{len(drives)} drive{'s' if len(drives) != 1 else ''}")
            self.disk_title.configure(text=f"{fmt_bytes(used, 0)} used of {fmt_bytes(total, 0)}"
                                      if total else "")
            self._show_specs()
        self._disk_tick += 1

    # ---- temperatures (read by the app's AlertWatcher) ------------------------------
    def _gpu_live(self):
        g = (self._sensors.get("gpus") or [None])[0]
        if not g:
            return ""
        parts = []
        if g.get("temp") is not None:
            parts.append(f"{g['temp']:.0f} °C")
        if g.get("load") is not None:
            parts.append(f"{g['load']:.0f}% busy")
        if g.get("mem_used") is not None and g.get("mem_total"):
            parts.append(f"{fmt_bytes(g['mem_used'] * 2 ** 20)} / {fmt_bytes(g['mem_total'] * 2 ** 20, 0)} VRAM")
        return " · ".join(parts)

    def show_sensors(self, s):
        self._sensors = s or {}
        if self._visible:
            self._show_specs()

    # ---- theme ----------------------------------------------------------------------
    def apply_colors(self, c):
        for g in (self.cpu_graph, self.mem_graph, self.core_grid, self.disk_list,
                  *[r[3] for r in self.proc_rows]):
            g.redraw()
        px = self.app.px
        lg = self.legend
        lg.delete("all")
        lg.configure(bg=c["surface"])
        x = 0
        for level, text in (("good", "Under 70% used"), ("warn", "70-90% used"), ("bad", "Over 90% - almost full")):
            lg.create_oval(x, px(3), x + px(8), px(11), fill=c[level], outline="")
            t = lg.create_text(x + px(13), px(7), text=text, anchor="w", fill=c["muted"], font=(FONT, 8))
            x = lg.bbox(t)[2] + px(16)
        lg.configure(width=x)


# ---- sensors: temperatures and GPU load (best effort: not every PC reports them) -------------
def _nvidia_smi():
    p = shutil.which("nvidia-smi")
    if p:
        return p
    p = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "nvidia-smi.exe")
    return p if os.path.isfile(p) else None


def read_sensors():
    """{'cpu_temp': °C or None, 'gpus': [{name, temp, load, mem_used, mem_total}]}. Slow-ish
    (a PowerShell call): run it off the UI thread, every few seconds at most."""
    out = {"cpu_temp": None, "gpus": []}
    try:                                     # thermal zones, in tenths of a kelvin; no admin needed
        rc, txt, _e = _powershell(
            "(Get-CimInstance Win32_PerfFormattedData_Counters_ThermalZoneInformation -ErrorAction Stop |"
            " ForEach-Object { $_.HighPrecisionTemperature }) -join ','", timeout=20)
        temps = [int(t) / 10 - 273.15 for t in re.findall(r"\d+", txt) if int(t) > 2000]
        temps = [t for t in temps if 5 < t < 125]                 # drop placeholder readings
        if temps:
            out["cpu_temp"] = round(max(temps))
    except (OSError, subprocess.TimeoutExpired, ValueError):
        pass
    smi = _nvidia_smi()
    if smi:
        try:
            rc, txt, _e = run_cmd([smi, "--query-gpu=name,temperature.gpu,utilization.gpu,memory.used,memory.total",
                                   "--format=csv,noheader,nounits"], timeout=10)
            for line in txt.strip().splitlines() if rc == 0 else []:
                f = [x.strip() for x in line.split(",")]
                if len(f) == 5:
                    num = lambda v: float(v) if re.fullmatch(r"[\d.]+", v) else None   # noqa: E731
                    out["gpus"].append({"name": f[0], "temp": num(f[1]), "load": num(f[2]),
                                        "mem_used": num(f[3]), "mem_total": num(f[4])})
        except (OSError, subprocess.TimeoutExpired):
            pass
    return out


class TrayIcon:
    """The app's icon in the notification area (next to the clock). Click it to open the app;
    right-click for a menu. Its notifications are the app's own (its icon, and clicking one
    opens the app). A hidden window with its own message loop runs on a thread; every action
    reaches Tk through app.ui."""

    WM_TRAY = 0x8001                       # WM_APP + 1: the icon's mouse messages
    MENU = ((1, "Open PRO Driver Updater"), (2, "Check everything now"), (0, ""), (3, "Quit"))

    def __init__(self, app, on_open, on_menu):
        from ctypes import wintypes as w
        self.app, self.on_open, self.on_menu = app, on_open, on_menu
        self.hwnd, self.shown, self._icon = None, False, None
        self._u32, self._sh = ctypes.WinDLL("user32", use_last_error=True), ctypes.WinDLL("shell32")

        class NID(ctypes.Structure):
            _fields_ = [("cbSize", w.DWORD), ("hWnd", w.HWND), ("uID", w.UINT), ("uFlags", w.UINT),
                        ("uCallbackMessage", w.UINT), ("hIcon", w.HICON), ("szTip", w.WCHAR * 128),
                        ("dwState", w.DWORD), ("dwStateMask", w.DWORD), ("szInfo", w.WCHAR * 256),
                        ("uVersion", w.UINT), ("szInfoTitle", w.WCHAR * 64), ("dwInfoFlags", w.DWORD),
                        ("guidItem", ctypes.c_byte * 16), ("hBalloonIcon", w.HICON)]
        self.NID = NID
        LRESULT = ctypes.c_ssize_t
        self.WNDPROC = ctypes.WINFUNCTYPE(LRESULT, w.HWND, w.UINT, w.WPARAM, w.LPARAM)
        u = self._u32
        u.DefWindowProcW.argtypes = [w.HWND, w.UINT, w.WPARAM, w.LPARAM]
        u.DefWindowProcW.restype = LRESULT
        u.CreateWindowExW.argtypes = [w.DWORD, w.LPCWSTR, w.LPCWSTR, w.DWORD, ctypes.c_int, ctypes.c_int,
                                      ctypes.c_int, ctypes.c_int, w.HWND, w.HMENU, w.HINSTANCE, w.LPVOID]
        u.CreateWindowExW.restype = w.HWND
        u.PostMessageW.argtypes = [w.HWND, w.UINT, w.WPARAM, w.LPARAM]
        u.TrackPopupMenu.argtypes = [w.HMENU, w.UINT, ctypes.c_int, ctypes.c_int, ctypes.c_int, w.HWND, w.LPVOID]
        u.AppendMenuW.argtypes = [w.HMENU, w.UINT, ctypes.c_size_t, w.LPCWSTR]
        u.CreatePopupMenu.restype = w.HMENU
        u.DestroyMenu.argtypes = [w.HMENU]
        u.SetForegroundWindow.argtypes = [w.HWND]
        u.CreateIconFromResourceEx.argtypes = [ctypes.c_char_p, w.DWORD, w.BOOL, w.DWORD, ctypes.c_int,
                                               ctypes.c_int, w.UINT]
        u.CreateIconFromResourceEx.restype = w.HICON
        u.DestroyIcon.argtypes = [w.HICON]
        self._sh.Shell_NotifyIconW.argtypes = [w.DWORD, ctypes.POINTER(NID)]
        self._ready = threading.Event()
        threading.Thread(target=self._run, daemon=True, name="tray").start()
        self._ready.wait(3)

    # ---- the tray thread ---------------------------------------------------
    def _run(self):
        from ctypes import wintypes as w
        u = self._u32
        self._taskbar_created = u.RegisterWindowMessageW("TaskbarCreated")

        def proc(hwnd, msg, wp, lp):
            try:
                if msg == self.WM_TRAY:
                    ev = lp & 0xFFFF
                    if ev in (0x0202, 0x0405):               # left click, or a click on its notification
                        self.app.ui(self.on_open)
                    elif ev == 0x0205:                       # right click: the menu
                        self._menu(hwnd)
                    return 0
                if msg == self._taskbar_created and self.shown:      # Explorer restarted: add it again
                    self._notify(0)
                    return 0
                if msg == 0x0010:                            # WM_CLOSE
                    if self.shown:
                        self._notify(2)
                    u.DestroyWindow(hwnd)
                    return 0
                if msg == 0x0002:                            # WM_DESTROY
                    u.PostQuitMessage(0)
                    return 0
            except Exception:
                pass
            return u.DefWindowProcW(hwnd, msg, wp, lp)
        self._proc = self.WNDPROC(proc)                      # kept: Windows calls it for the window's life

        class WNDCLASSW(ctypes.Structure):
            _fields_ = [("style", w.UINT), ("lpfnWndProc", self.WNDPROC), ("cbClsExtra", ctypes.c_int),
                        ("cbWndExtra", ctypes.c_int), ("hInstance", w.HINSTANCE), ("hIcon", w.HICON),
                        ("hCursor", w.HANDLE), ("hbrBackground", w.HBRUSH), ("lpszMenuName", w.LPCWSTR),
                        ("lpszClassName", w.LPCWSTR)]
        wc = WNDCLASSW(lpfnWndProc=self._proc, lpszClassName="ProDriverUpdaterTray")
        u.RegisterClassW(ctypes.byref(wc))
        self.hwnd = u.CreateWindowExW(0, "ProDriverUpdaterTray", "PRO Driver Updater tray", 0, 0, 0, 0, 0,
                                      None, None, None, None)
        size = u.GetSystemMetrics(49) or 16                  # SM_CXSMICON: the tray's icon size
        best = min(APP_ICON_PNG, key=lambda s: (s < size, abs(s - size)))
        png = base64.b64decode(APP_ICON_PNG[best])
        self._icon = u.CreateIconFromResourceEx(png, len(png), True, 0x00030000, size, size, 0)
        self._ready.set()
        msg = w.MSG()
        while u.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            u.TranslateMessage(ctypes.byref(msg))
            u.DispatchMessageW(ctypes.byref(msg))
        if self._icon:
            u.DestroyIcon(self._icon)

    def _menu(self, hwnd):
        u = self._u32
        m = u.CreatePopupMenu()
        for cmd, text in self.MENU:
            u.AppendMenuW(m, 0x800 if not cmd else 0, cmd, text or None)       # MF_SEPARATOR / MF_STRING
        from ctypes import wintypes as w
        pt = w.POINT()
        u.GetCursorPos(ctypes.byref(pt))
        u.SetForegroundWindow(hwnd)                          # so the menu closes when clicking elsewhere
        cmd = u.TrackPopupMenu(m, 0x0100 | 0x0002, pt.x, pt.y, 0, hwnd, None)   # RETURNCMD | RIGHTBUTTON
        u.PostMessageW(hwnd, 0, 0, 0)
        u.DestroyMenu(m)
        if cmd:
            self.app.ui(lambda: self.on_menu(cmd))

    def _notify(self, op, title="", text="", level="Info"):
        nid = self.NID()
        nid.cbSize = ctypes.sizeof(self.NID)
        nid.hWnd, nid.uID = self.hwnd, 1
        nid.uFlags = 0x01 | 0x02 | 0x04                      # MESSAGE | ICON | TIP
        nid.uCallbackMessage, nid.hIcon, nid.szTip = self.WM_TRAY, self._icon, "PRO Driver Updater"
        if title or text:
            nid.uFlags |= 0x10                               # NIF_INFO: a Windows notification
            nid.szInfoTitle, nid.szInfo = title[:63], text[:255]
            nid.dwInfoFlags = {"Warning": 0x02, "Error": 0x03}.get(level, 0x04)   # WARNING / ERROR / USER (app icon)
            nid.hBalloonIcon = self._icon
        return bool(self._sh.Shell_NotifyIconW(op, ctypes.byref(nid)))

    # ---- from the app ------------------------------------------------------
    def show(self):
        if self.hwnd and not self.shown:
            self.shown = self._notify(0)                     # NIM_ADD

    def hide(self):
        if self.hwnd and self.shown:
            self._notify(2)                                  # NIM_DELETE
            self.shown = False

    def notify(self, title, text, level="Info"):
        """Show a Windows notification from the tray icon (adds the icon if it isn't there)."""
        if not self.hwnd:
            return False
        self.show()
        return self.shown and self._notify(1, title, text, level)       # NIM_MODIFY

    def stop(self):
        if self.hwnd:
            self._u32.PostMessageW(self.hwnd, 0x0010, 0, 0)
            self.hwnd = None


_TRAY: "TrayIcon | None" = None        # the running app's tray icon, for windows_popup


def windows_popup(title, text, level="Warning"):
    """A Windows notification: from the app's tray icon when it has one (its icon; a click
    opens the app), else a notification-area balloon of its own. Fire and forget."""
    if _TRAY is not None and _TRAY.shown:
        try:
            if _TRAY.notify(title, text, level):
                return
        except Exception:
            pass
    script = ("Add-Type -AssemblyName System.Windows.Forms; Add-Type -AssemblyName System.Drawing;"
              "$n = New-Object System.Windows.Forms.NotifyIcon;"
              f"$n.Icon = [System.Drawing.SystemIcons]::{'Warning' if level == 'Warning' else 'Information'};"
              f"$n.Text = 'PRO Driver Updater'; $n.Visible = $true;"
              f"$n.ShowBalloonTip(10000, {_ps_quote(title)}, {_ps_quote(text)}, '{level}');"
              "Start-Sleep -Seconds 12; $n.Dispose()")
    try:
        subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                          "-Command", script], creationflags=CREATE_NO_WINDOW,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except OSError:
        pass


ALERT_DEFAULTS = {"on": True, "popup": True, "tray": False, "cpu": 90, "mem": 90, "cpu_temp": 90, "gpu_temp": 87}


class AlertWatcher:
    """Watches the PC in the background, whichever page is open: CPU or memory pinned high for
    five minutes, a hot CPU or graphics card, a drive that fills up. Each raises a bell item on
    the Dashboard and (at most once an hour per alert) a Windows notification. Cheap: one CPU and
    memory reading every 5 s; temperatures once a minute (every few seconds while Monitor is open)."""

    TICK_MS = 5000
    SUSTAIN = 300                   # seconds a reading must stay high before it counts
    COOLDOWN = 3600                 # seconds between two popups for the same alert
    SENSOR_EVERY = 60

    def __init__(self, app, start=True):
        self.app = app
        self.active = {}            # key -> bell item (dict, plus "at")
        self.sensors = None         # newest read_sensors() result
        self.fast_sensors = False   # Monitor is on screen
        self._prev = None
        self._since = {}
        self._popped = {}
        self._sensor_at = 0.0
        self._sensing = False
        self._listeners = []
        self._job = app.after(self.TICK_MS, self._tick) if start else None

    def cfg(self):
        c = dict(ALERT_DEFAULTS)
        c.update(self.app.settings.get("alerts", {}))
        return c

    def on_sensors(self, fn):
        self._listeners.append(fn)

    # ---- loop ----------------------------------------------------------------------------
    def _tick(self):
        self._job = self.app.after(self.TICK_MS, self._tick)
        try:
            self.check(time.time())
        except Exception as exc:                        # never let the watcher take the app down
            write_crash_log("alerts", repr(exc))

    def check(self, now, cpu=None, mem=None, drives=None):
        """One look. Readings can be passed in (tests); otherwise they are read here."""
        c = self.cfg()
        if not c["on"]:
            if self.active:
                self.active.clear()
                self._changed()
            self._since.clear()
            return
        if cpu is None:
            cur = cpu_times()
            cpu = usage_from(self._prev, cur) if self._prev else None
            self._prev = cur
        if mem is None:
            mem = memory_status()["pct"]
        before = set(self.active)
        m = int(self.SUSTAIN // 60)
        self._sustained("cpu", cpu, c["cpu"], now, "Your processor has been very busy",
                        f"Above {c['cpu']}% for over {m} minutes", "A program may be stuck. Open Monitor to see the busiest ones.")
        self._sustained("mem", mem, c["mem"], now, "Memory is almost used up",
                        f"Above {c['mem']}% for over {m} minutes", "Close programs you are not using, or see which use most in Monitor.")
        s = self.sensors or {}
        self._level("cpu_temp", s.get("cpu_temp"), c["cpu_temp"], "Your processor is running hot",
                    "°C", "Check that the fans and vents are not blocked.")
        for i, g in enumerate(s.get("gpus", [])):
            self._level(f"gpu_temp{i}", g.get("temp"), c["gpu_temp"], f"{g.get('name') or 'Graphics card'} is running hot",
                        "°C", "Check the case airflow; lower the game or render settings if it stays hot.")
        if drives is None and int(now) // 5 % 12 == 0:         # drives about once a minute
            try:
                drives = list_drives()
            except Exception:
                drives = None
        if drives is not None:
            for k in [k for k in self.active if k.startswith("disk:")]:
                if not any("disk:" + d["letter"] == k and d["pct"] >= 95 for d in drives):
                    del self.active[k]
            for d in drives:
                if d["pct"] >= 95 and not d.get("removable"):
                    self._raise("disk:" + d["letter"], f"Drive {d['letter']} is nearly full",
                                f"{fmt_bytes(d['free'], 1)} left", "Run Cleanup to free some space.", now, "clean")
        if now - self._sensor_at >= (5 if self.fast_sensors else self.SENSOR_EVERY) and not self._sensing:
            self._read_sensors(now)
        if set(self.active) != before:
            self._changed()

    def _sustained(self, key, value, limit, now, title, sub, detail):
        if value is None:
            return
        if value >= limit:
            self._since.setdefault(key, now)
            if now - self._since[key] >= self.SUSTAIN:
                self._raise(key, title, sub, detail, now, "monitor")
        elif value < limit - 10:
            self._since.pop(key, None)
            self.active.pop(key, None)

    def _level(self, key, value, limit, title, unit, detail):
        if value is None:
            return
        if value >= limit:
            self._raise(key, title, f"{value:.0f} {unit} (alert at {limit} {unit})", detail, time.time(), "monitor")
        elif value < limit - 8:
            self.active.pop(key, None)

    def _raise(self, key, title, sub, detail, now, icon):
        fresh = key not in self.active
        self.active[key] = dict(title=title, sub=sub, detail=detail, kind="bad", icon=icon,
                                at=self.active.get(key, {}).get("at", now))
        if fresh and self.cfg()["popup"] and now - self._popped.get(key, 0) >= self.COOLDOWN:
            self._popped[key] = now
            windows_popup(title, f"{sub}. {detail}")
            try:
                self.app.log(f"Alert: {title} ({sub})")
            except Exception:
                pass

    def _changed(self):
        dash = getattr(self.app, "dashboard", None)
        if dash is not None:
            dash.refresh()

    def _read_sensors(self, now):
        self._sensing = True
        self._sensor_at = now

        def work():
            try:
                s = read_sensors()
            except Exception:
                s = {"cpu_temp": None, "gpus": []}
            self.app.ui(lambda: self._sensors_ready(s))

        threading.Thread(target=work, daemon=True).start()

    def _sensors_ready(self, s):
        self._sensing = False
        self._sensor_at = time.time()
        self.sensors = s
        for fn in self._listeners:
            try:
                fn(s)
            except Exception:
                pass

    def stop(self):
        if self._job:
            self.app.after_cancel(self._job)
            self._job = None


def tidy_cpu_name(name):
    """'13th Gen Intel(R) Core(TM) i9-13900K' -> '13th Gen Intel Core i9-13900K'."""
    name = re.sub(r"\((R|TM|tm|r)\)|\bCPU\b|@.*$|\b\d+-Core Processor\b|\bProcessor\b", "", str(name))
    return " ".join(name.split())


def platform_cpu_name():
    """CPU name from the registry (instant), used until the full spec read finishes."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\CentralProcessor\0") as k:
            return tidy_cpu_name(winreg.QueryValueEx(k, "ProcessorNameString")[0])
    except Exception:
        return ""


class UpdatePanel(tk.Canvas):
    """The About card's app update panel: check GitHub for a newer release, show what's new,
    download it with a progress ring, then restart into the new version.
    States: idle, checking, current, available, downloading, ready, error, none."""

    GRADS = {"accent": ("#6a2ee0", "#c84fe6"), "good": ("#0e9f6e", "#5eead4"),
             "bad": ("#c2410c", "#fb923c"), "muted": ("#4b4766", "#8d87a8")}
    MOVING = ("checking", "downloading", "available")       # states with an animation

    def __init__(self, parent, app):
        super().__init__(parent, height=app.px(130), highlightthickness=0, bd=0)
        self.app, self.px = app, app.px
        self.state, self.rel, self.err, self.path = "idle", None, None, None
        self.p = self.shown_p = 0.0                         # download progress 0..1 (real / drawn)
        self.done_b = self.total_b = 0
        self.speed, self._speed_mark = 0.0, (0.0, 0)
        self.checked_at, self.phase, self._job = None, 0.0, None
        self._cancel = threading.Event()
        self._link = None
        self.f_head = tkfont.Font(root=self, family=HEAD, size=13, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=10)
        self.f_chip = tkfont.Font(root=self, family=HEAD, size=9, weight="bold")
        self.f_pct = tkfont.Font(root=self, family=HEAD, size=11, weight="bold")
        self.f_link = tkfont.Font(root=self, family=FONT, size=9, weight="bold")
        self.btn_host = tk.Frame(self, bd=0, highlightthickness=0,
                                 bg=(getattr(app, "c", None) or PALETTES["dark"])["surface"])
        self.btn = GradientButton(self.btn_host, text="Check for updates", style="Accent.TButton",
                                  command=self._primary)
        self.btn.pack(side="left")
        self.bind("<Configure>", lambda _e: self.redraw())
        self.tag_bind("link", "<Button-1>", lambda _e: self._open_page())
        self.tag_bind("link", "<Enter>", lambda _e: self.configure(cursor="hand2"))
        self.tag_bind("link", "<Leave>", lambda _e: self.configure(cursor=""))

    # ---- actions ----------------------------------------------------------------------
    def check(self, quiet=False):
        """Ask GitHub for the newest release (in the background)."""
        if self.state in ("checking", "downloading"):
            return
        self.state, self.err = "checking", None
        self._changed()

        def work():
            try:
                rel, err = fetch_latest_release(), None
            except UpdateError as e:
                rel, err = None, e
            except Exception as e:                              # never leave it spinning
                rel, err = None, UpdateError("fail", f"Something went wrong ({e}).")
            self.app.ui(lambda: self._checked(rel, err))
        threading.Thread(target=work, daemon=True).start()

    def _checked(self, rel, err):
        self.checked_at = time.time()
        if err is not None:
            self.state, self.err = ("none" if err.kind == "none" else "error"), err
        else:
            self.rel = rel
            self.state = "available" if is_newer(rel["version"]) else "current"
        self._changed()

    def download(self):
        if self.app.busy:
            self._fail(UpdateError("fail", "Another task is running. Update when it has finished."))
            return
        rel = self.rel
        self.state, self.err, self.p, self.shown_p = "downloading", None, 0.0, 0.0
        self.done_b, self.total_b, self.speed = 0, rel.get("size") or 0, 0.0
        self._speed_mark = (time.perf_counter(), 0)
        self._cancel.clear()
        self._changed()

        def progress(done, total):                           # (in the download thread)
            self.done_b, self.total_b = done, total or self.total_b
            self.p = done / self.total_b if self.total_b else 0.0
            t, b = self._speed_mark
            now = time.perf_counter()
            if now - t >= 0.5:
                self.speed = (done - b) / (now - t)
                self._speed_mark = (now, done)

        def work():
            try:
                path, err = download_update(rel, progress, self._cancel.is_set), None
            except UpdateError as e:
                path, err = None, e
            except Exception as e:
                path, err = None, UpdateError("fail", f"The download failed ({e}).")
            self.app.ui(lambda: self._downloaded(path, err))
        threading.Thread(target=work, daemon=True).start()

    def _downloaded(self, path, err):
        if err is not None:
            if err.kind == "cancel":
                self.state = "available"
                self._changed()
            else:
                self._fail(err)
            return
        self.path, self.p, self.state = path, 1.0, "ready"
        self._changed()

    def install(self):
        if self.app.busy:
            self._fail(UpdateError("fail", "Another task is running. Update when it has finished."))
            return
        try:
            install_update(self.path)
        except UpdateError as e:
            self._fail(e)
            return
        self.app.after(150, self.app.destroy)                # the helper takes it from here

    def _fail(self, err):
        self.state, self.err = "error", err
        self._changed()

    def _primary(self):
        s = self.state
        if s in ("idle", "current", "error", "none"):
            self.check()
        elif s == "available":
            if is_frozen_app() and self.rel.get("url"):
                self.download()
            else:
                self._open_page()
        elif s == "downloading":
            self._cancel.set()
        elif s == "ready":
            self.install()

    def _open_page(self):
        webbrowser.open((self.rel or {}).get("page") or UPDATE_PAGE)

    # ---- animation ----------------------------------------------------------------------
    def _changed(self):
        self._buttons()
        self.redraw()
        if self.state in self.MOVING and self._job is None and windows_animations_on():
            self._job = start_pulse(self)

    def _tick(self):
        self._job = None
        dt = pulse_step(self, 1.0)
        self.phase += dt
        self.shown_p += (self.p - self.shown_p) * min(1.0, dt * 8)
        try:
            if not self.winfo_viewable():                     # not on screen: look again later
                self._job = self.after(400, self._tick)
                return
        except tk.TclError:
            return
        self.redraw()
        if self.state in self.MOVING:
            self._job = next_pulse(self)

    def _buttons(self):
        s, frozen = self.state, is_frozen_app()
        label, style, state = {
            "idle": ("Check for updates", "Accent.TButton", "normal"),
            "checking": ("Checking…", "Accent.TButton", "disabled"),
            "current": ("Check again", "TButton", "normal"),
            "available": (("Download & install" if frozen and self.rel and self.rel.get("url")
                           else "Open release page"), "Accent.TButton", "normal"),
            "downloading": ("Cancel", "TButton", "normal"),
            "ready": ("Restart & update", "Accent.TButton", "normal"),
            "error": ("Try again", "Accent.TButton", "normal"),
            "none": ("Check again", "TButton", "normal"),
        }[s]
        self.btn.configure(text=label, style=style, state=state)

    # ---- drawing ---------------------------------------------------------------------------
    def _texts(self):
        """(headline, detail line) for the current state."""
        s, rel, v = self.state, self.rel or {}, (self.rel or {}).get("version", "")
        if s == "idle":
            return "Check for updates", f"You have version {APP_VERSION}. Updates come from the official GitHub releases."
        if s == "checking":
            return "Checking for updates…", "Asking GitHub for the newest release"
        if s == "current":
            ago = dash_ago(self.checked_at)
            return "You're up to date", f"Version {APP_VERSION} is the newest release  ·  checked {ago}"
        if s == "available":
            parts = []
            if rel.get("published"):
                parts.append("Released " + rel["published"].strftime("%d %b %Y").lstrip("0"))
            if rel.get("size"):
                parts.append(fmt_bytes(rel["size"], 1))
            if not is_frozen_app():
                parts.append("running from source: update it with git pull")
            elif not rel.get("url"):
                parts.append(f"this release has no {UPDATE_ASSET} attached")
            return f"Version {v} is available", "  ·  ".join(parts) or "A newer version is ready to download"
        if s == "downloading":
            done = fmt_bytes(self.done_b, 1)
            total = f" of {fmt_bytes(self.total_b, 1)}" if self.total_b else ""
            speed = f"  ·  {fmt_bytes(self.speed, 1)}/s" if self.speed > 0 else ""
            return f"Downloading version {v}", f"{done}{total}{speed}"
        if s == "ready":
            return f"Version {v} is ready to install", ("Checked and verified. The app closes, updates "
                                                        "itself and opens again in a few seconds.")
        if s == "none":
            return "No releases published yet", str(self.err or "")
        return "The update didn't finish", str(self.err or "")

    @aa_drawn
    def redraw(self):
        self.delete("all")
        c = getattr(self.app, "c", None)
        W = self.winfo_width()
        if not c or W < 200:
            return
        px, s = self.px, self.state
        surf = c["surface"]
        tint = blend(surf, c["accent"], 0.07)
        self.configure(bg=surf)
        if self.btn_host.cget("bg") != tint:
            self.btn_host.configure(bg=tint)
            self.btn._draw()
        pad, R = px(20), px(30)
        bx, hy = pad + px(8) + R, pad + px(8) + R             # badge centre (it heads the panel)
        x0 = bx + R + px(24)                                  # text column
        bw = self.btn.winfo_reqwidth()
        text_w = max(px(160), W - x0 - bw - pad * 2 - px(12))
        # the panel behind it all, with a soft accent tint (first, so everything sits on it;
        # at the current height: if the content needs another, the resize redraws it)
        round_rect(self, 1, 1, W - 2, int(float(self.cget("height"))) - 2, px(16), fill=tint,
                   outline=blend(surf, c["accent"], 0.28), width=max(1, px(1.2)))

        head, sub = self._texts()
        y = hy - px(28)
        t = self.create_text(x0, y, text=head, anchor="nw", font=self.f_head, fill=c["text"])
        y = self.bbox(t)[3] + px(4)
        t = self.create_text(x0, y, text=sub, anchor="nw", font=self.f_sub, width=text_w,
                             fill=c["bad"] if s == "error" else c["muted"])
        y = self.bbox(t)[3]

        rel = self.rel or {}
        if s in ("available", "downloading", "ready") and rel:  # Installed 1.1.0  ->  New 1.2.0
            y += px(12)
            cy = y + px(12)
            a = f"Installed {APP_VERSION}"
            aw = self.f_chip.measure(a) + px(22)
            round_rect(self, x0, cy - px(12), x0 + aw, cy + px(12), px(12), fill=surf,
                       outline=blend(surf, c["muted"], 0.5), width=max(1, px(1.2)))
            self.create_text(x0 + aw / 2, cy, text=a, font=self.f_chip, fill=c["muted"])
            ax = x0 + aw + px(10)
            self.create_line(ax, cy, ax + px(16), cy, fill=c["muted"], width=max(1.5, px(1.6)), capstyle="round")
            self.create_line(ax + px(11), cy - px(5), ax + px(16), cy, ax + px(11), cy + px(5),
                             fill=c["muted"], width=max(1.5, px(1.6)), capstyle="round", joinstyle="round")
            b = f"New {rel['version']}"
            nx = ax + px(26)
            nw = self.f_chip.measure(b) + px(22)
            g0, g1 = self.GRADS["accent"]
            round_rect(self, nx, cy - px(12), nx + nw, cy + px(12), px(12), fill=blend(g0, g1, 0.5), outline="")
            self.create_text(nx + nw / 2, cy, text=b, font=self.f_chip, fill="#ffffff")
            y = cy + px(12)
        if s in ("available", "ready") and rel.get("notes"):   # what's new
            y += px(14)
            self.create_text(x0, y, text="WHAT'S NEW", anchor="nw", font=self.f_link, fill=c["accent"])
            y += px(20)
            for line in rel["notes"]:
                self.create_oval(x0 + px(2), y + px(7), x0 + px(7), y + px(12), fill=c["accent"], outline="")
                t = self.create_text(x0 + px(16), y, text=line, anchor="nw", font=self.f_sub, width=text_w - px(16),
                                     fill=c["text"])
                y = self.bbox(t)[3] + px(4)

        # the action button, and a link to the release page under it
        self.create_window(W - pad - px(4), hy, window=self.btn_host, anchor="e")
        if rel or s == "none":
            lt = self.create_text(W - pad - px(4) - bw / 2, hy + px(34),
                                  text="Release notes on GitHub ↗" if rel else "Open GitHub releases ↗",
                                  font=self.f_link, fill=c["accent"], tags=("link",))
            self._link = self.bbox(lt)

        H = int(max(hy + R + px(8), y) + pad + px(4))
        self._badge(c, bx, hy, R, tint)
        if int(float(self.cget("height"))) != H:
            self.configure(height=H)

    def _badge(self, c, cx, cy, R, under):
        """The round badge: a lit gradient disc with a glyph for the state, a glow while an
        update waits, a spinner while checking and a progress ring while downloading."""
        px, s = self.px, self.state
        kind = {"current": "good", "error": "bad", "none": "muted"}.get(s, "accent")
        g0, g1 = self.GRADS[kind]
        if s == "available":                                  # a soft halo that breathes
            k = 0.5 + 0.5 * math.sin(self.phase * 2.6)
            for i, a in enumerate((0.10, 0.18, 0.28)):
                rr = R + px(4) + px(10) * (1 - i / 3) * (0.75 + 0.25 * k)
                self.create_oval(cx - rr, cy - rr, cx + rr, cy + rr, fill=blend(under, g1, a), outline="")
        if s == "downloading" or (s == "ready"):              # progress ring around the badge
            rr, w = R + px(7), max(3, px(4))
            self.create_oval(cx - rr, cy - rr, cx + rr, cy + rr, outline=blend(under, c["muted"], 0.25), width=w)
            ext = 359.9 * max(0.0, min(1.0, self.shown_p if s == "downloading" else 1.0))
            if ext > 1:
                self.create_arc(cx - rr, cy - rr, cx + rr, cy + rr, start=90, extent=-ext, style="arc",
                                outline=g1, width=w)
        if s == "checking":                                    # a spinner on a faint track
            rr, w = R + px(7), max(3, px(4))
            self.create_oval(cx - rr, cy - rr, cx + rr, cy + rr, outline=blend(under, c["muted"], 0.2), width=w)
            self.create_arc(cx - rr, cy - rr, cx + rr, cy + rr, start=-self.phase * 300, extent=100,
                            style="arc", outline=g1, width=w)
        # the disc: a gradient lit from the top left
        steps = 32                                             # fine enough that no rings show
        for i in range(steps):                                 # (smooth: drawn anti-aliased)
            f = 1 - i / steps
            ox, oy = -R * 0.16 * (1 - f), -R * 0.2 * (1 - f)
            self.create_oval(cx + ox - R * f, cy + oy - R * f, cx + ox + R * f, cy + oy + R * f,
                             fill=blend(g0, g1, i / (steps - 1)), outline="")
        wcol, lw = "#ffffff", max(2.5, px(3))
        if s == "downloading":
            self.create_text(cx, cy, text=f"{int(self.shown_p * 100)}%", font=self.f_pct, fill=wcol)
        elif s == "current" or s == "ready":                   # a check mark
            self.create_line(cx - R * 0.36, cy + R * 0.02, cx - R * 0.08, cy + R * 0.3, cx + R * 0.38, cy - R * 0.28,
                             fill=wcol, width=lw, capstyle="round", joinstyle="round")
        elif s in ("error", "none"):                           # !
            self.create_line(cx, cy - R * 0.38, cx, cy + R * 0.1, fill=wcol, width=lw, capstyle="round")
            d = lw * 0.62
            self.create_oval(cx - d, cy + R * 0.34 - d, cx + d, cy + R * 0.34 + d, fill=wcol, outline="")
        elif s == "available":                                 # download arrow into a tray
            self.create_line(cx, cy - R * 0.42, cx, cy + R * 0.12, fill=wcol, width=lw, capstyle="round")
            self.create_line(cx - R * 0.24, cy - R * 0.1, cx, cy + R * 0.14, cx + R * 0.24, cy - R * 0.1,
                             fill=wcol, width=lw, capstyle="round", joinstyle="round")
            self.create_line(cx - R * 0.38, cy + R * 0.22, cx - R * 0.38, cy + R * 0.4, cx + R * 0.38, cy + R * 0.4,
                             cx + R * 0.38, cy + R * 0.22, fill=wcol, width=lw, capstyle="round", joinstyle="round")
        else:                                                  # idle / checking: two turning arrows
            rr = R * 0.42
            turn = (self.phase * 200) if s == "checking" else 0
            for base in (40, 220):
                self.create_arc(cx - rr, cy - rr, cx + rr, cy + rr, start=base - turn, extent=120, style="arc",
                                outline=wcol, width=lw)
                a = math.radians(base - turn + 120)
                ax, ay = cx + rr * math.cos(a), cy - rr * math.sin(a)
                dx, dy = -math.sin(a), -math.cos(a)
                nx, ny = math.cos(a), -math.sin(a)
                hl, hw = R * 0.2, R * 0.16
                self.create_polygon(ax + dx * hl, ay + dy * hl, ax + nx * hw, ay + ny * hw,
                                    ax - nx * hw, ay - ny * hw, fill=wcol, outline=wcol)


class SettingsTab(ttk.Frame):
    """Appearance: dark/light theme and how much of the background blur shows through."""

    def __init__(self, app, parent):
        px = app.px
        super().__init__(parent, style="App.TFrame", padding=(0, px(14), 0, 0))
        self.app = app
        card = tk.Frame(self, highlightthickness=1, bd=0)
        card.pack(fill="x")
        app._cards.append(card)
        inner = ttk.Frame(card, style="Card.TFrame", padding=(px(22), px(18)))
        inner.pack(fill="x")
        inner.columnconfigure(1, weight=1)

        ttk.Label(inner, text="Theme", style="CardText.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(inner, text="Choose a dark or light look.", style="CardMuted.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(px(2), px(8)))
        btns = ttk.Frame(inner, style="Card.TFrame")
        btns.grid(row=0, column=2, rowspan=2, sticky="e")
        self.btn_dark = GradientButton(btns, text="Dark", width=10, command=lambda: app.set_theme("dark"))
        self.btn_light = GradientButton(btns, text="Light", width=10, command=lambda: app.set_theme("light"))
        self.btn_dark.pack(side="left")
        self.btn_light.pack(side="left", padx=(px(8), 0))

        ttk.Frame(inner, style="Divider.TFrame", height=1).grid(
            row=2, column=0, columnspan=3, sticky="ew", pady=px(14))

        ttk.Label(inner, text="Blur amount", style="CardText.TLabel").grid(row=3, column=0, sticky="w")
        self.pct_lbl = ttk.Label(inner, text="", style="CardText.TLabel", width=6, anchor="e")
        self.pct_lbl.grid(row=3, column=2, sticky="e")
        self.scale = ModernSlider(inner, px, command=self._moved, value=app.settings["blur"])
        self.scale.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(px(8), px(4)))
        ends = ttk.Frame(inner, style="Card.TFrame")
        ends.grid(row=5, column=0, columnspan=3, sticky="ew")
        ttk.Label(ends, text="Off (solid window)", style="CardMuted.TLabel").pack(side="left")
        ttk.Label(ends, text="Most see-through", style="CardMuted.TLabel").pack(side="right")
        self.note = ttk.Label(inner, text="", style="CardMuted.TLabel", wraplength=px(900), justify="left")
        self.note.grid(row=6, column=0, columnspan=3, sticky="w", pady=(px(12), 0))
        self._after = None

        # ---- Alerts ----
        acard = tk.Frame(self, highlightthickness=1, bd=0)
        acard.pack(fill="x", pady=(px(14), 0))
        app._cards.append(acard)
        al = ttk.Frame(acard, style="Card.TFrame", padding=(px(22), px(14)))
        al.pack(fill="x")
        al.columnconfigure(0, weight=1)
        self.alert_btns = {}
        for row, (key, title) in enumerate((("on", "PC alerts"),
                                            ("popup", "Windows notifications for alerts (at most hourly each)"),
                                            ("tray", "Minimise to the notification area, next to the clock"))):
            ttk.Label(al, text=title, style="CardText.TLabel").grid(row=row * 3, column=0, sticky="w",
                                                                   pady=(px(14) if row else 0, 0))
            b = ttk.Frame(al, style="Card.TFrame")
            b.grid(row=row * 3, column=1, rowspan=2, sticky="e", pady=(px(14) if row else 0, 0))
            on = GradientButton(b, text="On", width=8, command=lambda k=key: self._set_alert(k, True))
            off = GradientButton(b, text="Off", width=8, command=lambda k=key: self._set_alert(k, False))
            on.pack(side="left")
            off.pack(side="left", padx=(px(8), 0))
            self.alert_btns[key] = (on, off)
        self.alert_note = ttk.Label(al, text="", style="CardMuted.TLabel", wraplength=px(760), justify="left")
        self.alert_note.grid(row=1, column=0, sticky="w", pady=(px(2), 0))
        al.bind("<Configure>", lambda e: self.alert_note.configure(wraplength=max(px(200), e.width - px(440))),
                add="+")

        self.refresh()

        # ---- About ----
        about = tk.Frame(self, highlightthickness=1, bd=0)
        about.pack(fill="x", pady=(px(14), 0))
        app._cards.append(about)
        ai = ttk.Frame(about, style="Card.TFrame", padding=(px(22), px(18)))
        ai.pack(fill="x")
        self.about_title = ttk.Label(ai, text="About PRO Driver Updater", style="CardText.TLabel",
                                     font=(HEAD, 11, "bold"))
        self.about_title.pack(anchor="w")
        self.about_version = ttk.Label(ai, text=f"Current Version: {APP_VERSION}", style="CardText.TLabel")
        self.about_version.pack(anchor="w", pady=(px(6), 0))
        self.about_copy = ttk.Label(ai, text="Copyright 2025-2027 Gene's PRO Apps Inc. All rights reserved",
                                    style="CardMuted.TLabel")
        self.about_copy.pack(anchor="w", pady=(px(2), 0))
        admin = is_admin()
        self.about_admin = ttk.Label(
            ai, text="\u25CF Administrator" if admin else "\u25CF Not elevated (scan only)",
            style="CardGood.TLabel" if admin else "CardWarn.TLabel", font=(FONT, 10, "bold"))
        self.about_admin.pack(anchor="w", pady=(px(8), 0))
        ttk.Frame(ai, style="Divider.TFrame", height=1).pack(fill="x", pady=(px(16), px(16)))
        self.update_panel = UpdatePanel(ai, app)
        self.update_panel.pack(fill="x")
        self._auto_checked = False
        self.bind("<Map>", self._first_show, add="+")

    def _first_show(self, _e=None):
        """Look for an app update the first time Settings is opened in a session."""
        if not self._auto_checked:
            self._auto_checked = True
            self.after(400, self.update_panel.check)

    def apply_colors(self, c):
        self.scale.set_colors(c["surface"], c["surface2"], c["accent"])
        self.update_panel.redraw()

    def _moved(self, _value=None):
        v = self.scale.get()
        self.pct_lbl.configure(text="Off" if v == 0 else f"{v}%")
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(80, lambda: self.app.set_blur(v))   # wait until the drag settles

    def refresh(self):
        """Sync widgets with the app state (theme buttons, slider, status text)."""
        app = self.app
        for name, style in self.theme_button_styles(app.theme).items():
            getattr(self, "btn_" + name).configure(style=style)
        cfg = dict(ALERT_DEFAULTS, **app.settings.get("alerts", {}))
        for key, (on, off) in self.alert_btns.items():
            on.configure(style="Accent.TButton" if cfg[key] else "TButton")
            off.configure(style="TButton" if cfg[key] else "Accent.TButton")
        self.alert_note.configure(text=(
            f"Bell warnings when the processor or memory stays above {cfg['cpu']}% for 5 minutes, the "
            f"processor passes {cfg['cpu_temp']} °C or the graphics card {cfg['gpu_temp']} °C, or a drive is 95% full.")
            if cfg["on"] else "Off: nothing is watched in the background.")
        # (These lines used to sit after the return in theme_button_styles, so they never ran:
        # the blur percentage and its explanation were never shown.)
        v = app.settings["blur"]
        self.scale.set(v, notify=False)
        self.pct_lbl.configure(text="Off" if v == 0 else f"{v}%")
        if not app.glass_ok:
            msg = "The blur effect needs Windows 10 (version 1809) or newer, so it is unavailable here."
        elif v == 0:
            msg = "Blur is off. Slide right to let a frosted view of your desktop show behind the window."
        elif not app.glass_on:
            msg = "Windows did not accept the blur effect, so the window stays solid."
        else:
            msg = ("Blur is on. Cards, tables and logs stay solid so text is easy to read; the "
                   "sidebar and background are frosted glass.")
        self.note.configure(text=msg)

    def _set_alert(self, key, value):
        self.app.settings.setdefault("alerts", {})[key] = value
        save_settings(self.app.settings)
        self.refresh()
        if key == "tray":
            self.app.sync_tray()
        w = getattr(self.app, "alerts", None)
        if w is not None:
            w.check(time.time())                         # clears the bell at once when turned off

    def theme_button_styles(self, theme):
        """Style of the Dark / Light buttons when `theme` is active (the active one is filled).
        Also tells background pre-rendering what these buttons will look like."""
        return {name: "Accent.TButton" if theme == name else "TButton" for name in ("dark", "light")}


# --------------------------------------------------------------------------
# Dashboard: widget cards summarising every tab (hero health banner, stat cards
# with trend lines, live activity chart, checks list, storage). Scan results are
# saved (settings["dash"]) so the dashboard is filled as soon as the app opens.
# --------------------------------------------------------------------------
DASH_UPDATE_KEYS = ("drivers", "pkg:Programs", "pkg:Python", "pkg:.NET", "pkg:VC++")
DASH_RUNTIME_KEYS = ("pkg:Python", "pkg:.NET", "pkg:VC++")


def dash_ago(ts):
    if not ts:
        return "never"
    s = max(0, time.time() - ts)
    if s < 90:
        return "just now"
    if s < 3600:
        return f"{int(s // 60)} min ago"
    if s < 86400:
        return f"{int(s // 3600)} h ago"
    if s < 2 * 86400:
        return "yesterday"
    return datetime.datetime.fromtimestamp(ts).strftime("%d %b")


def windows_display_name():
    """The signed-in user's display name (first name), else the account name."""
    try:
        size = ctypes.c_ulong(256)
        buf = ctypes.create_unicode_buffer(256)
        if ctypes.windll.secur32.GetUserNameExW(3, buf, ctypes.byref(size)) and buf.value.strip():
            name = buf.value.strip()
            if "," in name:                                   # "Last, First"
                name = name.split(",", 1)[1].strip()
            return name.split()[0]
    except Exception:
        pass
    return os.environ.get("USERNAME", "") or "there"


def smooth_points(pts, lo, hi, steps=8):
    """Catmull-Rom curve through flat [x0, y0, x1, y1, ...] points; y kept within lo..hi.
    Returns a flat list. Used for both a line and its filled area, so they always match
    (Tk's own smooth=True rounds a filled polygon's corners into a blob)."""
    P = [(pts[i], pts[i + 1]) for i in range(0, len(pts), 2)]
    if len(P) < 3:
        return list(pts)
    out = []
    for i in range(len(P) - 1):
        p0, p1, p2 = P[max(0, i - 1)], P[i], P[i + 1]
        p3 = P[min(len(P) - 1, i + 2)]
        for k in range(steps):
            t = k / steps
            t2, t3 = t * t, t * t * t
            x = 0.5 * (2 * p1[0] + (-p0[0] + p2[0]) * t + (2 * p0[0] - 5 * p1[0] + 4 * p2[0] - p3[0]) * t2
                       + (-p0[0] + 3 * p1[0] - 3 * p2[0] + p3[0]) * t3)
            y = 0.5 * (2 * p1[1] + (-p0[1] + p2[1]) * t + (2 * p0[1] - 5 * p1[1] + 4 * p2[1] - p3[1]) * t2
                       + (-p0[1] + 3 * p1[1] - 3 * p2[1] + p3[1]) * t3)
            out += [x, max(lo, min(hi, y))]
    out += [P[-1][0], max(lo, min(hi, P[-1][1]))]
    return out


def _corner_masks(cv, x0, y0, x1, y1, r, fill):
    """Paint the four corner areas outside a rounded rectangle (gives square-drawn
    content like a gradient rounded corners)."""
    steps = 8
    for cx, cy, ox, oy, a0 in ((x0 + r, y0 + r, x0, y0, 180), (x1 - r, y0 + r, x1, y0, 270),
                               (x1 - r, y1 - r, x1, y1, 0), (x0 + r, y1 - r, x0, y1, 90)):
        pts = [ox, oy]
        for k in range(steps + 1):
            a = math.radians(a0 + 90 * k / steps)
            pts += [cx + r * math.cos(a), cy + r * math.sin(a)]
        cv.create_polygon(pts, fill=fill, outline=fill)


CARD_RADIUS = 18          # logical px; dashboard widgets and every other card share it


def round_card_corners(card, c, px, flush=False, inner=None, edge=None, radius=CARD_RADIUS, inner_bottom=None):
    # flush=True: the widget draws its own border (a ttk Notebook), so the caps sit exactly on
    # its edge instead of over a frame's 1-px highlight border.
    """Give a plain bordered card frame rounded corners: a small canvas in each corner paints
    the page colour outside the curve and the card colour (plus border) inside it, using the
    same rounded shape as the dashboard widgets. On glass the outside is the colour key, so
    the corners are see-through. Cards whose top is a table use the heading colour up there.
    inner / edge: the inside and border colours instead of the card's ("" = no border), e.g.
    for the purple sidebar panel. inner_bottom: the inside colour of the bottom two corners
    (the sidebar panel's gradient ends in another colour)."""
    R = px(radius)
    caps = getattr(card, "_round_caps", None)
    if caps is None:
        caps = []
        o = 0 if flush else 1
        for corner, relx, rely, anchor, dx, dy in (("nw", 0, 0, "nw", -o, -o), ("ne", 1, 0, "ne", o, -o),
                                                    ("sw", 0, 1, "sw", -o, o), ("se", 1, 1, "se", o, o)):
            cv = tk.Canvas(card, width=R, height=R, highlightthickness=0, bd=0)
            cv.place(relx=relx, rely=rely, anchor=anchor, x=dx, y=dy)   # over the 1-px border too
            caps.append((corner, cv))
        card._round_caps = caps
    try:
        holder = card.nametowidget(card.select()) if isinstance(card, ttk.Notebook) else card
        table_top = any(isinstance(ch, ttk.Treeview) for ch in holder.winfo_children())
    except (tk.TclError, KeyError):
        table_top = False
    big = 3 * R
    # A border's 1-px line must sit on the cap's last pixel column/row (where the card's own
    # border is), so bordered shapes end 1 px in. A borderless panel fills right to the edge;
    # ending 1 px in there left a step where the right/bottom caps meet the panel.
    far = R if edge == "" else R - 1
    for corner, cv in caps:
        cv.delete("all")
        cv.configure(bg=c["bg"])
        x0 = 0 if corner in ("nw", "sw") else far - big
        y0 = 0 if corner in ("nw", "ne") else far - big
        fill = inner or (c["surface2"] if (table_top and corner in ("nw", "ne")) else c["surface"])
        if inner_bottom and corner in ("sw", "se"):
            fill = inner_bottom
        img = getattr(cv, "_aa_image", None) or AAImage(cv)
        cv._aa_image = img
        # A 1 px border is drawn through pixel centres (+0.5), so it is as crisp as the card's
        # own straight border it joins; at whole pixels it smeared over two, lighter, with a step.
        o5 = 0.5 if edge != "" else 0.0
        with AALayer(cv, img, bg=c["bg"], box=(0, 0, R, R)):     # a smooth curve, not stair steps
            round_rect(cv, x0 + o5, y0 + o5, x0 + big + o5, y0 + big + o5, R, fill=fill,
                       outline=c["border"] if edge is None else edge)
        tk.Misc.lift(cv)


class DashCard(tk.Canvas):
    """Rounded widget card drawn on a canvas; subclasses draw their content in draw()."""

    def __init__(self, parent, app, height=100):
        super().__init__(parent, height=app.px(height), highlightthickness=0, bd=0)
        self.app, self.px = app, app.px
        self.f_small = (FONT, 8, "bold")                 # used by the borrowed sidebar icons
        self._commands = {}                              # canvas button tag -> command (None = disabled)
        self.bind("<Configure>", lambda _e: self.redraw())

    def _press(self, tag):
        command = self._commands.get(tag)
        if command:
            command()

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        self.delete("all")
        self.configure(bg=c["bg"])
        w, h = self.winfo_width(), self.winfo_height()
        if w < 40 or h < 40:
            return
        px = self.px
        if not self.app.glass_on:                        # soft shadow (it would smear over glass)
            round_rect(self, px(2), px(4), w - px(1), h - 1, px(18), outline="",
                       fill=blend(c["bg"], "#000000", 0.18 if self.app.theme == "dark" else 0.05))
        self.card_box(c, w, h)
        self.draw(c, w, h)

    def tip_image(self):
        """The anti-aliased picture for a hover tooltip's box (drawn above the card's text)."""
        img = self.__dict__.get("_tip_img")
        if img is None:
            img = self._tip_img = AAImage(self)
        return img

    def card_box(self, c, w, h):
        px = self.px
        round_rect(self, 1, 1, w - px(3), h - px(4), px(CARD_RADIUS), fill=c["surface"], outline=c["border"])

    def heading(self, c, x, y, text):
        px = self.px
        round_rect(self, x, y - px(8), x + px(16), y + px(8), px(4), fill=c["accent"], outline="")
        return self.create_text(x + px(26), y, text=text, anchor="w", fill=c["text"], font=(HEAD, 11, "bold"))

    def draw(self, c, w, h):
        pass

    def button(self, x0, y0, x1, y1, text, fill, fg, tag, command, font=None, enabled=True):
        """A rounded canvas button; clicking any of its items runs command."""
        px = self.px
        round_rect(self, x0, y0, x1, y1, min(px(10), (y1 - y0) / 2), fill=fill, outline="", tags=(tag,))
        self.create_text((x0 + x1) / 2, (y0 + y1) / 2, text=text, fill=fg,
                         font=font or (HEAD, 10, "bold"), tags=(tag,))
        # Bound once per tag: binding again on every redraw leaked memory, and left a button
        # that had since been disabled still clickable.
        if tag not in self._commands:
            self.tag_bind(tag, "<Button-1>", lambda _e, t=tag: self._press(t))
            self.tag_bind(tag, "<Enter>", lambda _e, t=tag: self._commands.get(t) and self.configure(cursor="hand2"))
            self.tag_bind(tag, "<Leave>", lambda _e: self.configure(cursor=""))
        self._commands[tag] = command if enabled else None


def nice_max(v, steps=4):
    """A round top for a chart axis that has `steps` equal steps (at least `steps`)."""
    v = max(float(v or 0), 1.0)
    unit = 10 ** max(0, math.floor(math.log10(v / steps)))
    for m in (1, 2, 2.5, 5, 10):
        if steps * unit * m >= v:
            return steps * unit * m
    return steps * unit * 10


def draw_pill(cv, c, px, x1, y, text, font=None):
    """A small outlined label, right-aligned at x1 (like the period pickers in the cards)."""
    font = font or (FONT, 8)
    t = cv.create_text(x1 - px(10), y, text=text, anchor="e", fill=c["muted"], font=font)
    b = cv.bbox(t)
    round_rect(cv, b[0] - px(10), b[1] - px(5), x1, b[3] + px(5), px(7), fill=c["surface"],
               outline=blend(c["surface"], c["border"], 1.0))
    cv.tag_raise(t)
    return b[0] - px(10)


def draw_arrow(cv, x, y, up, col, px):
    """A small solid up/down arrow (the trend marks next to the figures)."""
    s = px(4)
    if up:
        cv.create_polygon(x, y - s, x - s, y + s * 0.2, x - s * 0.35, y + s * 0.2, x - s * 0.35, y + s,
                          x + s * 0.35, y + s, x + s * 0.35, y + s * 0.2, x + s, y + s * 0.2, fill=col, outline=col)
    else:
        cv.create_polygon(x, y + s, x - s, y - s * 0.2, x - s * 0.35, y - s * 0.2, x - s * 0.35, y - s,
                          x + s * 0.35, y - s, x + s * 0.35, y - s * 0.2, x + s, y - s * 0.2, fill=col, outline=col)


class MiniStatCard(DashCard):
    """Small figure card: title, big figure, a filled trend line, and the change since last
    time with an up/down arrow (green when it's good news, red when not)."""

    def __init__(self, parent, app, title, colour="accent"):
        super().__init__(parent, app, height=112)
        self.title, self.colour = title, colour
        self.value, self.note, self.delta, self.kind, self.up, self.series = "-", "", "", "muted", None, []
        self.on_click = None
        self.bind("<Button-1>", lambda _e: self.on_click and self.on_click())

    def set(self, value, note, delta, kind, up, series, on_click=None):
        self.value, self.note, self.delta, self.kind, self.up = value, note, delta, kind, up
        self.series, self.on_click = list(series), on_click
        self.configure(cursor="hand2" if on_click else "")
        self.redraw()

    def draw(self, c, w, h):
        px = self.px
        h -= px(4)                                          # card_box ends px(4) above h
        tall = h >= px(100)                                 # short card (small window): tighter, no note
        t = self.create_text(px(22), px(24 if tall else 20), text=self.title, anchor="w", fill=c["text"],
                             font=(FONT, 10 if tall else 9))
        vy = h * 0.50 if tall else h - px(20)
        v = self.create_text(px(22), vy, text=self.value, anchor="w", fill=c["text"],
                             font=(HEAD, 19 if tall else 15, "bold"))
        if tall:
            self.create_text(px(22), h - px(20), text=self.note, anchor="w", fill=c["muted"], font=(FONT, 8))
        if self.delta:
            col = c.get(self.kind, c["muted"]) if self.kind != "muted" else c["muted"]
            dy = h - px(20)
            d = self.create_text(w - px(24), dy, text=self.delta, anchor="e", fill=col, font=(FONT, 8, "bold"))
            if self.up is not None:
                draw_arrow(self, self.bbox(d)[0] - px(7), dy, self.up, col, px)
        col = c.get(self.colour, self.colour)               # trend line, top right
        gx0 = max(w * 0.52, (self.bbox(v)[2] if tall else self.bbox(t)[2]) + px(24))
        gx1 = w - px(24)
        gy0, gy1 = (px(18), h * 0.60) if tall else (px(12), h - px(36))
        if gy1 - gy0 < px(12):
            return
        data = self.series[-12:]
        if gx1 - gx0 < px(40):
            return
        if len(data) < 2 or max(data) == min(data):
            ym = gy1 - px(6)
            self.create_line(gx0, ym, gx1, ym, fill=blend(c["surface"], col, 0.6 if len(data) >= 2 else 0.25),
                             width=max(2, px(2)), dash=() if len(data) >= 2 else (3, 4))
            return
        lo, hi = min(data), max(data)
        pts = []
        for k, val in enumerate(data):
            pts += [gx0 + (gx1 - gx0) * k / (len(data) - 1), gy1 - (gy1 - gy0) * ((val - lo) / (hi - lo) * 0.85 + 0.08)]
        curve = smooth_points(pts, gy0, gy1)
        for band, a in ((1.0, 0.10), (0.55, 0.10)):          # a fill that fades downwards
            pts2 = [curve[i] if i % 2 == 0 else curve[i] + (gy1 - curve[i]) * (1 - band) for i in range(len(curve))]
            self.create_polygon([gx0, gy1] + pts2 + [gx1, gy1], fill=blend(c["surface"], col, a * 2), outline="")
        self.create_line(curve, fill=col, width=max(2, px(2.5)), capstyle="round", joinstyle="round")


class BarCard(DashCard):
    """Bar chart card: title, a period-style label, the big figure, then rounded gradient
    bars with their names under them. Hover a bar for its details; click to open its page."""

    def __init__(self, parent, app, title, colour="accent"):
        super().__init__(parent, app, height=236)
        self.title, self.colour = title, colour
        self.value, self.unit, self.pill = "-", "", ""
        self.bars, self.top, self.fmt = [], 4, str          # bars: dicts label, value, tip, open
        self.hover = None
        self._slots = []
        self.f_lab = tkfont.Font(root=self, family=FONT, size=8)
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def set(self, value, unit, pill, bars, top, fmt: "typing.Callable[[typing.Any], str]" = str):
        self.value, self.unit, self.pill, self.bars, self.top, self.fmt = value, unit, pill, bars, top, fmt
        self.redraw()

    def _at(self, x, y):
        return next((i for i, (x0, x1, y0, y1) in enumerate(self._slots) if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            ok = i is not None and i < len(self.bars) and self.bars[i].get("open")
            self.configure(cursor="hand2" if ok else "")
            self.redraw()

    def _motion(self, e):
        self._set_hover(self._at(e.x, e.y))

    def _click(self, e):
        i = self._at(e.x, e.y)
        if i is not None and i < len(self.bars) and self.bars[i].get("open"):
            self.bars[i]["open"]()

    def draw(self, c, w, h):
        px = self.px
        h -= px(4)
        self.create_text(px(22), px(26), text=self.title, anchor="w", fill=c["text"], font=(FONT, 10))
        if self.pill:
            draw_pill(self, c, px, w - px(22), px(26), self.pill)
        v = self.create_text(px(22), px(60), text=self.value, anchor="w", fill=c["text"], font=(HEAD, 19, "bold"))
        if self.unit:
            self.create_text(self.bbox(v)[2] + px(8), px(64), text=self.unit, anchor="w", fill=c["muted"], font=(FONT, 9))
        x0, x1, y0, y1 = px(64), w - px(22), px(98), h - px(36)        # left: room for "100%"
        self._slots = []
        if y1 - y0 < px(30) or x1 - x0 < px(60):
            return
        col = c.get(self.colour, self.colour)
        light = blend(col, c["surface"], 0.62)
        step = 1 if (y1 - y0) / 4 >= px(16) else 2 if (y1 - y0) / 2 >= px(16) else 4   # thin out when short
        for t in range(step, 5, step):                       # axis figures, no grid (as in the cards)
            y = y1 - (y1 - y0) * t / 4
            self.create_text(px(22), y, text=self.fmt(self.top * t / 4), anchor="w", fill=c["muted"], font=(FONT, 8))
        n = max(1, len(self.bars))
        slot = (x1 - x0) / n
        bw = max(px(6), min(px(14), slot * 0.38))
        for i, b in enumerate(self.bars):
            cx = x0 + slot * (i + 0.5)
            self._slots.append((cx - slot / 2, cx + slot / 2, y0 - px(20), h))
            hot = i == self.hover
            label = b["label"] if self.f_lab.measure(b["label"]) <= slot - px(6) else b.get("short", b["label"])
            self.create_text(cx, y1 + px(17), text=label, fill=c["text"] if hot else c["muted"], font=self.f_lab)
            val = b.get("value")
            if val is None:                                  # not checked yet: an empty ring
                self.create_oval(cx - bw / 2, y1 - bw, cx + bw / 2, y1, fill="",
                                 outline=blend(c["surface"], c["muted"], 0.6), width=max(1, px(1.5)))
                continue
            top_col = blend(col, "#ffffff", 0.12) if hot else col
            hgt = max(bw, (y1 - y0) * min(1.0, val / self.top)) if val > 0 else bw * 0.6
            ytop = y1 - hgt
            if hgt <= bw:                                    # too short for a body: one round blob
                self.create_oval(cx - bw / 2, ytop, cx + bw / 2, y1, fill=light if val == 0 else top_col, outline="")
                continue
            self.create_oval(cx - bw / 2, ytop, cx + bw / 2, ytop + bw, fill=top_col, outline="")
            self.create_oval(cx - bw / 2, y1 - bw, cx + bw / 2, y1, fill=light, outline="")
            steps = max(4, int((hgt - bw) / px(3)))
            seg = (hgt - bw) / steps
            for k in range(steps):                           # saturated at the top, lighter below
                yy = ytop + bw / 2 + k * seg
                self.create_rectangle(cx - bw / 2, yy, cx + bw / 2, yy + seg + 1,
                                      fill=blend(top_col, light, k / max(1, steps - 1)), outline="")
        if self.hover is not None and self.hover < len(self.bars):   # details of the hovered bar
            b = self.bars[self.hover]
            cx = x0 + slot * (self.hover + 0.5)
            val = b.get("value")
            ytop = y1 - (max(bw, (y1 - y0) * min(1.0, val / self.top)) if val else bw)
            tip = b.get("tip", "")
            t = self.create_text(0, 0, text=tip, font=(HEAD, 9, "bold"))
            tw = self.bbox(t)[2] - self.bbox(t)[0]
            self.delete(t)
            bw2, bh = tw + px(22), px(28)
            tx = min(max(cx, bw2 / 2 + px(6)), w - bw2 / 2 - px(8))
            ty = max(px(6), ytop - px(12) - bh)
            with AALayer(self, self.tip_image(), on_top=True):   # over the labels drawn earlier
                round_rect(self, tx - bw2 / 2 + px(1), ty + px(2), tx + bw2 / 2 + px(1), ty + bh + px(2), px(8),
                           fill=blend(c["surface"], "#000000", 0.10), outline="")
                round_rect(self, tx - bw2 / 2, ty, tx + bw2 / 2, ty + bh, px(8), fill=c["surface"],
                           outline=blend(c["surface"], c["border"], 1.0))
            self.create_text(tx, ty + bh / 2, text=tip, fill=c["text"], font=(HEAD, 9, "bold"))


class LineCard(DashCard):
    on_click: "typing.Any"
    """Two smooth lines over the last 60 seconds (CPU and memory), a legend, and a small white
    value card on the line (under the pointer, otherwise at the newest reading)."""

    def __init__(self, parent, app):
        super().__init__(parent, app, height=250)
        self.cpu, self.mem = [], []
        self.hover_x = None
        self.on_click = None
        self.bind("<Motion>", lambda e: self._set_hover(e.x))
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", lambda _e: self.on_click and self.on_click())

    def _set_hover(self, x):
        if x != self.hover_x:
            self.hover_x = x
            self.redraw()

    def push(self, cpu, mem):
        self.cpu.append(cpu)
        self.mem.append(mem)
        del self.cpu[:-60], self.mem[:-60]
        self.redraw()

    def draw(self, c, w, h):
        px = self.px
        h -= px(4)
        purple, orange = c["accent"], c["orange"]
        self.create_text(px(22), px(26), text="System activity", anchor="w", fill=c["text"], font=(FONT, 10))
        lx = draw_pill(self, c, px, w - px(22), px(26), "Last 60 s") - px(18)
        for name, col in (("Memory", orange), ("CPU", purple)):        # legend, right to left
            t = self.create_text(lx, px(26), text=name, anchor="e", fill=c["muted"], font=(FONT, 9))
            lx = self.bbox(t)[0] - px(7)
            self.create_oval(lx - px(8), px(22), lx, px(30), fill=col, outline="")
            lx -= px(22)
        cpu_now = self.cpu[-1] if self.cpu else None
        v = self.create_text(px(22), px(60), text=f"{cpu_now:.0f}%" if cpu_now is not None else "-", anchor="w",
                             fill=c["text"], font=(HEAD, 19, "bold"))
        mem_now = self.mem[-1] if self.mem else None
        self.create_text(self.bbox(v)[2] + px(8), px(64), anchor="w", fill=c["muted"], font=(FONT, 9),
                         text="CPU now" + (f"  ·  memory {mem_now:.0f}%" if mem_now is not None else ""))
        x0, x1, y0, y1 = px(60), w - px(24), px(100), h - px(36)
        if x1 - x0 < px(80) or y1 - y0 < px(40):
            return
        grid = blend(c["surface"], c["border"], 0.55)
        roomy = (y1 - y0) / 4 >= px(16)                      # short chart: label every other line
        for k, lab in enumerate(("100%", "75%", "50%", "25%", "0%")):
            y = y0 + (y1 - y0) * k / 4
            self.create_line(x0, y, x1, y, fill=grid)
            if roomy or k % 2 == 0:
                self.create_text(px(22), y, text=lab, anchor="w", fill=c["muted"], font=(FONT, 8))
        for k, lab in enumerate(("60 s", "45 s", "30 s", "15 s", "now")):
            self.create_text(x0 + (x1 - x0) * k / 4, y1 + px(17), text=lab, fill=c["muted"], font=(FONT, 8))

        def pts_for(series):
            pts, off = [], 60 - len(series)
            for k, val in enumerate(series):
                pts += [x0 + (x1 - x0) * (off + k) / 59, y1 - (y1 - y0) * max(0.0, min(100.0, val)) / 100]
            return pts
        if len(self.cpu) < 2:
            self.create_text((x0 + x1) / 2, (y0 + y1) / 2, text="Collecting live readings…", fill=c["muted"],
                             font=(FONT, 10))
            return
        self.create_line(smooth_points(pts_for(self.mem), y0, y1, 5), fill=orange, width=max(2, px(2.5)),
                         capstyle="round", joinstyle="round")
        self.create_line(smooth_points(pts_for(self.cpu), y0, y1, 5), fill=purple, width=max(2, px(2.5)),
                         capstyle="round", joinstyle="round")
        n, off = len(self.cpu), 60 - len(self.cpu)
        if self.hover_x is not None and x0 <= self.hover_x <= x1:
            k = max(0, min(n - 1, int(round((self.hover_x - x0) / (x1 - x0) * 59)) - off))
        else:
            k = n - 1
        bx = x0 + (x1 - x0) * (off + k) / 59
        by = y1 - (y1 - y0) * max(0.0, min(100.0, self.cpu[k])) / 100
        r = px(5)
        self.create_oval(bx - r, by - r, bx + r, by + r, fill=c["surface"], outline=purple, width=max(2, px(2.5)))
        ago = n - 1 - k
        small = "now" if ago == 0 else f"{ago} s ago"
        big = f"CPU {self.cpu[k]:.0f}%  ·  RAM {self.mem[k]:.0f}%"
        t = self.create_text(0, 0, text=big, font=(HEAD, 9, "bold"))
        tw = self.bbox(t)[2] - self.bbox(t)[0]
        self.delete(t)
        cw, ch = tw + px(24), px(44)
        cx = min(max(bx, x0 + cw / 2), x1 - cw / 2)
        top = by - px(14) - ch
        if top < px(72):                                      # no room above: show it below the dot
            top = by + px(14)
        with AALayer(self, self.tip_image(), on_top=True):       # over the axis labels drawn earlier
            round_rect(self, cx - cw / 2 + px(1), top + px(2), cx + cw / 2 + px(1), top + ch + px(2), px(9),
                       fill=blend(c["surface"], "#000000", 0.10), outline="")
            round_rect(self, cx - cw / 2, top, cx + cw / 2, top + ch, px(9), fill=c["surface"],
                       outline=blend(c["surface"], c["border"], 1.0))
        self.create_text(cx - cw / 2 + px(12), top + px(13), text=small, anchor="w", fill=c["muted"], font=(FONT, 7))
        self.create_text(cx - cw / 2 + px(12), top + px(29), text=big, anchor="w", fill=c["text"],
                         font=(HEAD, 9, "bold"))


class DonutCard(DashCard):
    """Storage as two rings (used outside, free inside) with both amounts below."""

    def __init__(self, parent, app):
        super().__init__(parent, app, height=250)
        self.used = self.free = 0
        self.drives = 0
        self.on_clean = None
        self._link = None
        self.bind("<Motion>", self._motion)
        self.bind("<Button-1>", self._click)

    def set(self, used, free, drives, on_clean):
        self.used, self.free, self.drives, self.on_clean = used, free, drives, on_clean
        self.redraw()

    def _in_link(self, e):
        b = self._link
        return b is not None and b[0] <= e.x <= b[2] and b[1] <= e.y <= b[3]

    def _motion(self, e):
        self.configure(cursor="hand2" if self._in_link(e) else "")

    def _click(self, e):
        if self._in_link(e) and self.on_clean:
            self.on_clean()

    def draw(self, c, w, h):
        px = self.px
        h -= px(4)
        purple, orange = c["accent"], c["orange"]
        self.create_text(px(22), px(26), text="Storage", anchor="w", fill=c["text"], font=(FONT, 10))
        t = self.create_text(w - px(24), px(26), text="Free up space ›", anchor="e", fill=c["accent"],
                             font=(FONT, 9, "bold"))
        b = self.bbox(t)
        self._link = (b[0] - px(6), b[1] - px(6), b[2] + px(6), b[3] + px(6))
        total = self.used + self.free
        v = self.create_text(px(22), px(60), text=fmt_bytes(total, 1) if total else "-", anchor="w",
                             fill=c["text"], font=(HEAD, 19, "bold"))
        n = self.drives
        self.create_text(self.bbox(v)[2] + px(8), px(64), anchor="w", fill=c["muted"], font=(FONT, 9),
                         text=f"on {n} drive{'s' if n != 1 else ''}" if n else "")
        if not total:
            return
        for val, label, col, anchor, x in ((self.used, "Used", purple, "w", px(22)),
                                           (self.free, "Free", orange, "e", w - px(24))):
            self.create_text(x, h - px(36), text=fmt_bytes(val, 1), anchor=anchor, fill=c["text"],
                             font=(HEAD, 13, "bold"))
            t = self.create_text(x, h - px(14), text=label, anchor=anchor, fill=c["muted"], font=(FONT, 8))
            if anchor == "w":
                self.move(t, px(14), 0)
                dx = x + px(4)
            else:
                dx = self.bbox(t)[0] - px(10)
            self.create_oval(dx - px(4), h - px(18), dx + px(4), h - px(10), fill=col, outline="")
        foot = px(52)
        top, bottom = px(82), h - foot
        R = min((bottom - top) / 2, (w - px(60)) / 2) - px(2)
        if R < px(22):                                       # too short for rings: one slim split bar
            y = (top + bottom) / 2
            bh = px(10)
            if bottom - top < bh + px(4):
                return
            bx0, bx1 = px(22), w - px(24)
            split = bx0 + (bx1 - bx0) * self.used / total
            round_rect(self, bx0, y - bh / 2, bx1, y + bh / 2, bh / 2, fill=orange, outline="")
            round_rect(self, bx0, y - bh / 2, max(bx0 + bh, split), y + bh / 2, bh / 2, fill=purple, outline="")
            return
        cx, cy = w / 2, (top + bottom) / 2
        wd = max(4, min(px(13), R * 0.2))
        track = blend(c["surface"], c["text"], 0.06)
        for rad, frac, col in ((R - wd / 2, self.used / total, purple), (R - wd * 2.1, self.free / total, orange)):
            self.create_oval(cx - rad, cy - rad, cx + rad, cy + rad, outline=track, width=wd)
            ext = 359.9 * frac
            if ext < 1:
                continue
            self.create_arc(cx - rad, cy - rad, cx + rad, cy + rad, start=90, extent=-ext, style="arc",
                            outline=col, width=wd)
            for ang in (90, 90 - ext):                       # round ends
                a = math.radians(ang)
                ex, ey = cx + rad * math.cos(a), cy - rad * math.sin(a)
                self.create_oval(ex - wd / 2, ey - wd / 2, ex + wd / 2, ey + wd / 2, fill=col, outline="")
        if R >= px(48):                                      # room inside the rings for the figure
            pct = 100.0 * self.used / total
            self.create_text(cx, cy - px(2), text=f"{pct:.0f}%", fill=c["text"], font=(HEAD, 12, "bold"))
            self.create_text(cx, cy + px(15), text="used", fill=c["muted"], font=(FONT, 8))


def frame_delay(t0, frame_ms):
    """Milliseconds until the next frame boundary of an animation that started at t0
    (perf_counter). Aiming at a fixed timeline, rather than waiting frame_ms after each
    frame, keeps the pace near 60 fps even though Windows timers fire in ~15.6 ms steps."""
    elapsed = (time.perf_counter() - t0) * 1000
    return max(1, int((elapsed // frame_ms + 1) * frame_ms - elapsed))


# A widget's looping 'pulse' (a loading shimmer, a spinner) at ~60 fps, its motion measured
# in real time so it runs at the same speed however often frames arrive:
#   start:  self._job = start_pulse(self)        each frame:  self.phase += pulse_step(self, speed)
#   next:   self._job = next_pulse(self)         (speed: phase units per second)
def start_pulse(widget):
    widget._pulse_t0 = widget._pulse_last = time.perf_counter()
    return widget.after(16, widget._tick)


def pulse_step(widget, per_second):
    now = time.perf_counter()
    dt = min(0.1, max(0.0, now - getattr(widget, "_pulse_last", now)))
    widget._pulse_last = now
    return per_second * dt


def next_pulse(widget):
    return widget.after(frame_delay(getattr(widget, "_pulse_t0", time.perf_counter()), 16), widget._tick)


_snap_api = None


def _snapshot_api():
    """Private user32/gdi32 handles with 64-bit-safe signatures (kept apart from
    ctypes.windll so other code's argtypes settings don't clash with these)."""
    global _snap_api
    if _snap_api is None:
        from ctypes import wintypes as wt
        vp = ctypes.c_void_p
        u, g = ctypes.WinDLL("user32"), ctypes.WinDLL("gdi32")
        for f, args, res in (
                (u.GetDC, [vp], vp), (u.ReleaseDC, [vp, vp], ctypes.c_int),
                (u.PrintWindow, [vp, vp, ctypes.c_uint], wt.BOOL),
                (u.GetClientRect, [vp, ctypes.POINTER(wt.RECT)], wt.BOOL),
                (u.ClientToScreen, [vp, ctypes.POINTER(wt.POINT)], wt.BOOL),
                (g.CreateCompatibleDC, [vp], vp), (g.DeleteDC, [vp], wt.BOOL),
                (g.SelectObject, [vp, vp], vp), (g.DeleteObject, [vp], wt.BOOL),
                (g.CreateDIBSection, [vp, vp, ctypes.c_uint, ctypes.POINTER(vp), vp, wt.DWORD], vp),
                (g.GdiFlush, [], wt.BOOL)):
            f.argtypes, f.restype = args, res
        _snap_api = (u, g, wt)
    return _snap_api


class _BitmapInfoHeader(ctypes.Structure):
    _fields_ = [("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_int32), ("biHeight", ctypes.c_int32),
                ("biPlanes", ctypes.c_uint16), ("biBitCount", ctypes.c_uint16),
                ("biCompression", ctypes.c_uint32), ("biSizeImage", ctypes.c_uint32),
                ("biXPelsPerMeter", ctypes.c_int32), ("biYPelsPerMeter", ctypes.c_int32),
                ("biClrUsed", ctypes.c_uint32), ("biClrImportant", ctypes.c_uint32)]


def snapshot_widget(widget, bg, blank=()):
    """Picture of what widget shows right now, as a PhotoImage, or None if it can't be had.
    It comes from the window's own rendering (PrintWindow), so other windows lying on top
    don't end up in it. blank: widgets drawn over this one (e.g. the window buttons) whose
    area is painted over with bg, so a copy of them doesn't slide away with the picture."""
    if sys.platform != "win32":
        return None
    try:
        u, g, wt = _snapshot_api()
        hwnd = int(widget.winfo_toplevel().wm_frame(), 16)
        rc, pt = wt.RECT(), wt.POINT(0, 0)
        if not (u.GetClientRect(hwnd, ctypes.byref(rc)) and u.ClientToScreen(hwnd, ctypes.byref(pt))):
            return None
        cw, ch = rc.right, rc.bottom
        x, y = widget.winfo_rootx() - pt.x, widget.winfo_rooty() - pt.y
        w, h = widget.winfo_width(), widget.winfo_height()
        if w < 8 or h < 8 or x < 0 or y < 0 or x + w > cw or y + h > ch:
            return None
        bih = _BitmapInfoHeader(ctypes.sizeof(_BitmapInfoHeader), cw, -ch, 1, 32, 0, 0, 0, 0, 0, 0)
        bits = ctypes.c_void_p()
        sdc = u.GetDC(None)
        mem = g.CreateCompatibleDC(sdc)
        bmp = g.CreateDIBSection(sdc, ctypes.byref(bih), 0, ctypes.byref(bits), None, 0)
        try:
            if not (mem and bmp and bits.value):
                return None
            old = g.SelectObject(mem, bmp)
            ok = u.PrintWindow(hwnd, mem, 3)          # PW_CLIENTONLY | PW_RENDERFULLCONTENT
            g.GdiFlush()
            g.SelectObject(mem, old)
            if not ok:
                return None
            stride = cw * 4
            raw = ctypes.string_at(bits.value + y * stride, h * stride)
        finally:
            if bmp:
                g.DeleteObject(bmp)
            if mem:
                g.DeleteDC(mem)
            u.ReleaseDC(None, sdc)
        row0, rw = x * 4, w * 4
        bgra = b"".join(raw[r * stride + row0:r * stride + row0 + rw] for r in range(h))
        if not bgra.strip(b"\x00"):                   # all black: the capture didn't work
            return None
        rgb = bytearray(w * h * 3)
        rgb[0::3], rgb[1::3], rgb[2::3] = bgra[2::4], bgra[1::4], bgra[0::4]
        img = tk.PhotoImage(master=widget, format="ppm", data=b"P6\n%d %d\n255\n" % (w, h) + bytes(rgb))
        ox, oy = widget.winfo_rootx(), widget.winfo_rooty()
        for b in blank:
            if b is None or not b.winfo_ismapped():
                continue
            x0, y0 = max(0, b.winfo_rootx() - ox), max(0, b.winfo_rooty() - oy)
            x1 = min(w, b.winfo_rootx() - ox + b.winfo_width())
            y1 = min(h, b.winfo_rooty() - oy + b.winfo_height())
            if x1 > x0 and y1 > y0:
                img.put(bg, to=(x0, y0, x1, y1))
        return img
    except Exception:
        return None


class CoverFade:
    """Seamless changes of a big area (a page switch, the scan screen lifting off): a picture
    of the area as it is now goes into a borderless see-through window laid exactly over it,
    the area underneath changes at once, then the picture glides a little and fades away.
    Only that window's place and opacity change each frame, which the desktop compositor
    does on its own: nothing in the app moves or is drawn again, so it stays smooth however
    heavy the area is (moving a widget makes Windows repaint everything in it every frame)."""

    def __init__(self, app):
        self.app = app
        self.lay = self.cv = None
        self.state = None

    def _layer(self):
        try:
            if self.lay is not None and self.lay.winfo_exists():
                return True
        except tk.TclError:
            pass
        try:
            lay = tk.Toplevel(self.app)
            lay.withdraw()
            lay.overrideredirect(True)
            lay.transient(self.app)                   # kept above the app window, out of the taskbar
            lay.attributes("-alpha", 1.0)
            cv = tk.Canvas(lay, highlightthickness=0, bd=0)
            cv.pack(fill="both", expand=True)
        except tk.TclError:
            return False
        self.lay, self.cv = lay, cv
        return True

    @property
    def busy(self):
        return self.state is not None

    def cover(self, widget, keep_clear=None):
        """Lay a picture of widget over it. keep_clear: a widget that may float over the left
        part of it (the sidebar), which is left uncovered. False if it can't be done."""
        self.finish()
        app, c = self.app, getattr(self.app, "c", None)
        try:
            if not c or not windows_animations_on() or app.state() == "iconic" or not widget.winfo_viewable():
                return False
        except tk.TclError:
            return False
        shot = snapshot_widget(widget, c["bg"])
        if shot is None:
            return False
        try:
            x, y = widget.winfo_rootx(), widget.winfo_rooty()
            w, h = widget.winfo_width(), widget.winfo_height()
            dx = 0
            if keep_clear is not None and keep_clear.winfo_ismapped():
                dx = max(0, min(w - 8, keep_clear.winfo_rootx() + keep_clear.winfo_width() - x))
            if not self._layer():
                raise tk.TclError("no layer")
            lay, cv = self.lay, self.cv
            assert lay is not None and cv is not None
            cv.delete("all")
            cv.configure(bg=c["bg"])
            cv.create_image(-dx, 0, image=shot, anchor="nw")
            lay.attributes("-alpha", 1.0)
            lay.geometry(f"{w - dx}x{h}+{x + dx}+{y}")
            lay.deiconify()
            lay.lift(app)
            lay.update_idletasks()                    # on screen before what's underneath changes
        except tk.TclError:
            self._free(shot)
            return False
        self.state = {"img": shot, "job": None, "pos": (x + dx, y)}
        return True

    def reveal(self, d=1, dur=0.22, glide=26):
        """Glide the picture (up for d = 1, down for d = -1) while it fades out. It waits for
        what's underneath to finish painting first (heavy pages take 20-60 ms), so the fade
        itself never stutters."""
        state = self.state
        if not state:
            return
        app, lay = self.app, self.lay
        x, y = state["pos"]
        glide = app.px(glide)
        hold = {"since": time.perf_counter(), "last": time.perf_counter(), "calm": 0, "t0": None}

        def tick():
            if self.state is not state or lay is None:
                return
            now = time.perf_counter()
            if hold["t0"] is None:
                gap, hold["last"] = now - hold["last"], now
                hold["calm"] = hold["calm"] + 1 if gap < 0.022 else 0
                if hold["calm"] >= 2 or now - hold["since"] > 0.15:
                    hold["t0"] = now
                else:
                    state["job"] = app.after(8, tick)
                    return
            t = min(1.0, (now - hold["t0"]) / dur)
            try:
                if app.state() == "iconic":                # minimised meanwhile: land it
                    t = 1.0
                fade = t * t * (3 - 2 * t)                 # smooth start and end
                move = 1 - (1 - t) ** 3                    # glides off quickly, settles softly
                lay.attributes("-alpha", max(0.0, 1.0 - fade))
                lay.geometry(f"+{x}+{int(round(y - d * glide * move))}")
            except tk.TclError:
                t = 1.0
            if t < 1:
                state["job"] = app.after(frame_delay(hold["t0"], 16), tick)
            else:
                state["job"] = None
                self.finish()
        try:
            app.update_idletasks()                         # laid out while still covered
        except tk.TclError:
            pass
        tick()

    def finish(self):
        """End it at once (the picture gone)."""
        state, self.state = self.state, None
        if not state:
            return
        if state["job"]:
            try:
                self.app.after_cancel(state["job"])
            except tk.TclError:
                pass
        try:
            if self.lay is not None and self.cv is not None:
                self.lay.withdraw()
                self.cv.delete("all")
        except tk.TclError:
            pass
        self._free(state["img"])

    def _free(self, img):
        # Free the picture (~10 MB) now. Left to Python it waited for the cycle collector, so
        # quick page switching piled up hundreds of MB before it ran.
        try:
            self.app.tk.call("image", "delete", img.name)
        except tk.TclError:
            pass


class PageNotebook(ttk.Notebook):
    before_switch: "typing.Any"                       # set by the App (see CoverFade)
    """The notebook that holds the app's pages. before_switch(tab_id), if set, is called
    just before a page switch and may return a function to run right after it (the app
    uses this for the page push animation). Every way of switching pages goes through
    select(), so the sidebar, the dashboard links and notifications all animate alike."""

    before_switch = None

    def select(self, tab_id=None):
        if tab_id is None or self.before_switch is None:
            return super().select(tab_id)
        try:
            after = self.before_switch(tab_id)
        except Exception:
            after = None
        result = super().select(tab_id)
        if after is not None:
            after()
        return result


# ---- Drivers page widgets -------------------------------------------------------------
DRIVER_CLASS_NAMES = {
    "net": "Network", "display": "Display", "media": "Audio", "audioendpoint": "Audio",
    "hidclass": "Input", "keyboard": "Input", "mouse": "Input", "system": "System",
    "usb": "USB", "bluetooth": "Bluetooth", "scsiadapter": "Storage", "hdc": "Storage",
    "diskdrive": "Storage", "monitor": "Monitor", "camera": "Camera", "image": "Camera",
    "printer": "Printer", "firmware": "Firmware", "softwarecomponent": "Software component",
    "extension": "Extension", "biometric": "Biometric", "sensor": "Sensor",
    "otherhardware": "Other hardware", "smartcardreader": "Card reader",
    "volume": "Storage", "volumesnapshot": "Storage", "cdrom": "Storage", "processor": "Processor",
    "softwaredevice": "Software device", "printqueue": "Printer", "computer": "System",
    "securitydevices": "Security", "ports": "Ports", "battery": "Battery",
    "wpd": "Portable device", "usbdevice": "USB", "audioprocessingobject": "Audio"}


def short_date(iso):
    """'2026-11-02' -> '2 Nov 2026'; anything else comes back unchanged."""
    try:
        d = datetime.date.fromisoformat(iso or "")
        return f"{d.day} {d:%b %Y}"
    except ValueError:
        return iso or ""


def driver_kind(klass):
    """Friendly name for a Windows Update driver class ('Net' -> 'Network')."""
    raw = (klass or "").strip()
    key = re.sub(r"[^a-z]", "", raw.lower())
    if key in DRIVER_CLASS_NAMES:
        return DRIVER_CLASS_NAMES[key]
    return raw.capitalize() if raw.isupper() else (raw or "Driver")   # 'RAZER DEVICE' -> 'Razer device'


def driver_row(u):
    """How one Windows Update driver entry is shown: (name, details line, date, size).
    Titles read like 'Intel Corporation - Net - 23.80.0.3'; the device model is the clearer
    name when Windows Update gives one, and the version moves to the details line."""
    title = (u.get("title") or "").strip()
    m = re.search(r"\s-\s*v?(\d+(?:\.\d+)+)\s*$", title)
    version = m.group(1) if m else ""
    kind = driver_kind(u.get("klass"))
    name = (u.get("model") or "").strip()
    if not name:                     # 'Realtek Semiconductor Corp. - MEDIA' -> '... audio driver'
        parts = [p.strip() for p in (title[:m.start()] if m else title).split(" - ") if p.strip()]
        rest = [p for p in parts if driver_kind(p) != kind]
        name = f"{rest[0]} {kind.lower()} driver" if rest else (title or "")
    bits = [(u.get("manufacturer") or "").strip(), kind]
    if version:
        bits.append("version " + version)
    if u.get("note"):
        bits.append(u["note"])
    return (name or "Driver update", " · ".join(b for b in bits if b), short_date(u.get("date")),
            u.get("size") or "")


def draw_status_glyph(cv, kind, cx, cy, col, px, phase=0.0):
    """Small line icon for a status: search, download, check, alert or spin (an arc that
    turns with phase, in degrees)."""
    lw = max(2, px(2))
    if kind == "search":
        cv.create_oval(cx - px(7), cy - px(7), cx + px(4), cy + px(4), outline=col, width=lw)
        cv.create_line(cx + px(3), cy + px(3), cx + px(8), cy + px(8), fill=col, width=lw, capstyle="round")
    elif kind == "download":
        cv.create_line(cx, cy - px(8), cx, cy + px(3), fill=col, width=lw, capstyle="round")
        cv.create_line(cx - px(5), cy - px(2), cx, cy + px(3), cx + px(5), cy - px(2), fill=col,
                       width=lw, capstyle="round", joinstyle="round")
        cv.create_line(cx - px(7), cy + px(8), cx + px(7), cy + px(8), fill=col, width=lw, capstyle="round")
    elif kind == "check":
        cv.create_line(cx - px(7), cy, cx - px(2), cy + px(5), cx + px(8), cy - px(6), fill=col,
                       width=lw, capstyle="round", joinstyle="round")
    elif kind == "trash":
        cv.create_line(cx - px(8), cy - px(5), cx + px(8), cy - px(5), fill=col, width=lw, capstyle="round")
        cv.create_line(cx - px(2.5), cy - px(5), cx - px(2.5), cy - px(8), cx + px(2.5), cy - px(8),
                       cx + px(2.5), cy - px(5), fill=col, width=lw)
        cv.create_line(cx - px(6), cy - px(2), cx - px(5), cy + px(8), cx + px(5), cy + px(8),
                       cx + px(6), cy - px(2), fill=col, width=lw, joinstyle="round")
    elif kind == "alert":
        cv.create_line(cx, cy - px(8), cx, cy + px(2), fill=col, width=lw, capstyle="round")
        r = px(1.6)
        cv.create_oval(cx - r, cy + px(6) - r, cx + r, cy + px(6) + r, fill=col, outline=col)
    else:                                                        # spin
        r = px(8)
        cv.create_arc(cx - r, cy - r, cx + r, cy + r, start=-phase, extent=270, style="arc",
                      outline=col, width=lw)


class StatusIcon(tk.Canvas):
    """Rounded, tinted square with a status glyph (the Drivers status card's icon). The
    spin glyph turns while a task runs, unless Windows animations are off."""

    def __init__(self, parent, px):
        self.px, self.size = px, px(46)
        super().__init__(parent, width=self.size, height=self.size, highlightthickness=0, bd=0)
        self.kind, self.col, self.bg_col, self.phase, self._job = "search", "#888888", "#000000", 0.0, None

    def show(self, kind, col, bg):
        self.kind, self.col, self.bg_col = kind, col, bg
        self.configure(bg=bg)
        self._draw()
        if kind == "spin" and self._job is None and windows_animations_on():
            self._job = start_pulse(self)

    def _tick(self):
        self._job = None
        if self.kind != "spin":
            return
        self.phase += pulse_step(self, 364)
        self._draw()
        self._job = next_pulse(self)

    @aa_drawn
    def _draw(self):
        self.delete("all")
        s = self.size
        round_rect(self, 0, 0, s, s, self.px(13), fill=blend(self.bg_col, self.col, 0.16), outline="")
        draw_status_glyph(self, self.kind, s / 2, s / 2, self.col, self.px, self.phase)


class SegmentedTabs(tk.Canvas):
    """A quiet segmented control that drives a ttk.Notebook (whose own tabs are hidden):
    one rounded track, with the open tab raised as a card-coloured pill that slides to the
    tab you pick. set_count() puts a small count or status word after a tab's name."""

    SLIDE_S = 0.18

    def __init__(self, parent, notebook, px):
        self.nb, self.px, self.h = notebook, px, px(38)
        super().__init__(parent, height=self.h, width=px(300), highlightthickness=0, bd=0)
        self.f_lab = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_cnt = tkfont.Font(root=self, family=FONT, size=9)
        self.c, self.labels, self.spans, self.sel, self.hover = None, [], [], -1, None
        self.counts, self.track_w = {}, px(300)
        self._pill, self._job = None, None             # the pill's drawn (x0, x1), while sliding too
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        notebook.bind("<<NotebookTabChanged>>", lambda _e: self.refresh(), add="+")

    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["bg"])
        self.refresh()

    def set_count(self, index, text, kind=None):
        """Small text after tab index's name (a count, or a word like 'Update'); kind picks
        its colour (warn, good, bad), muted when None. Empty text removes it."""
        if text:
            self.counts[index] = (str(text), kind)
        else:
            self.counts.pop(index, None)
        self.refresh()

    def refresh(self):
        old = self.sel
        try:
            tabs = self.nb.tabs()
            self.labels = [self.nb.tab(t, "text") for t in tabs]
            self.sel = self.nb.index(self.nb.select()) if tabs else -1
        except tk.TclError:
            self.labels, self.sel = [], -1
        pad, x, self.spans = self.px(16), self.px(3), []
        for i, text in enumerate(self.labels):
            w = 2 * pad + self.f_lab.measure(text)
            if i in self.counts:
                w += self.px(6) + self.f_cnt.measure(self.counts[i][0])
            self.spans.append((x, x + w))
            x += w
        self.track_w = x + self.px(3)
        if int(float(self.cget("width"))) != self.track_w:
            self.configure(width=self.track_w)
        target = self.spans[self.sel] if 0 <= self.sel < len(self.spans) else None
        if old != self.sel and old >= 0 and self._pill is not None and target is not None:
            self._slide(self._pill)
        elif self._job is None:
            self._pill = target
            self._draw()

    def _slide(self, start):
        if self._job is not None:
            self.after_cancel(self._job)
            self._job = None
        if not windows_animations_on():
            self._pill = self.spans[self.sel]
            self._draw()
            return
        t0 = time.perf_counter()

        def tick():
            t = min(1.0, (time.perf_counter() - t0) / self.SLIDE_S)
            e = 1 - (1 - t) ** 3
            tx0, tx1 = self.spans[self.sel] if 0 <= self.sel < len(self.spans) else start
            self._pill = (start[0] + (tx0 - start[0]) * e, start[1] + (tx1 - start[1]) * e)
            self._draw()
            self._job = self.after(frame_delay(t0, 16), tick) if t < 1 else None
        tick()

    @aa_drawn
    def _draw(self):
        self.delete("all")
        c = self.c
        if not c or not self.spans:
            return
        h, px, r = self.h, self.px, self.px(11)
        round_rect(self, 0, 0, self.track_w, h, r, fill=blend(c["bg"], c["text"], 0.06), outline="")
        if self._pill:
            x0, x1 = self._pill
            round_rect(self, x0, px(3), x1, h - px(3), r - px(3), fill=c["surface"], outline=c["border"])
        for i, (x0, x1) in enumerate(self.spans):
            on = i == self.sel
            fg = c["text"] if on else blend(c["muted"], c["text"], 0.5) if i == self.hover else c["muted"]
            label, cnt = self.labels[i], self.counts.get(i)
            lw = self.f_lab.measure(label)
            total = lw + (px(6) + self.f_cnt.measure(cnt[0]) if cnt else 0)
            tx = (x0 + x1 - total) / 2
            self.create_text(tx, h / 2, text=label, anchor="w", font=self.f_lab, fill=fg)
            if cnt:
                col = c.get(cnt[1], c["muted"]) if cnt[1] else c["muted"]
                self.create_text(tx + lw + px(6), h / 2, text=cnt[0], anchor="w", font=self.f_cnt, fill=col)

    def _hit(self, x):
        return next((i for i, (x0, x1) in enumerate(self.spans) if x0 <= x <= x1), None)

    def _on_motion(self, e):
        i = self._hit(e.x)
        if i != self.hover:
            self.hover = i
            self.configure(cursor="hand2" if i is not None and i != self.sel else "")
            self._draw()

    def _on_leave(self, _e):
        if self.hover is not None:
            self.hover = None
            self._draw()

    def _on_click(self, e):
        i = self._hit(e.x)
        if i is not None and i != self.sel:
            try:
                self.nb.select(self.nb.tabs()[i])
            except tk.TclError:
                pass


class DriverList(tk.Canvas):
    """The Drivers page's list of available updates, drawn on a canvas. Each row has a round
    tick, an icon for the driver's class, the name over a muted details line, and the date
    and size on the right (or the row's install status). Above the rows: Select all and the
    restore-point switch. With no rows it shows an empty state, or pulsing placeholder rows
    while scanning. Only the visible rows are drawn, so long lists stay quick."""

    def __init__(self, parent, app, restore_var, on_toggle, on_toggle_all):
        super().__init__(parent, highlightthickness=0, bd=0, takefocus=1)
        self.app, self.px = app, app.px
        px = self.px
        self.restore_var, self.on_toggle, self.on_toggle_all = restore_var, on_toggle, on_toggle_all
        self.c = None
        self.rows = []                    # dicts: iid, name, detail, date, size, kind
        self.status = {}                  # iid -> (kind, text); kind: busy, ok or failed
        self.mode, self.empty = "empty", ("search", "", "")
        self.top, self.hover, self.focus_i, self.kb = 0, None, 0, False
        self.head_h, self.row_h = px(48), px(64)
        self._hits, self._job, self.phase = [], None, 0.0
        self.f_name = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=9)
        self.f_head = tkfont.Font(root=self, family=HEAD, size=9, weight="bold")
        self.f_title = tkfont.Font(root=self, family=HEAD, size=12, weight="bold")
        self.f_body = tkfont.Font(root=self, family=FONT, size=10)
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<MouseWheel>", self._on_wheel)
        self.bind("<Up>", lambda _e: self._key_move(-1))
        self.bind("<Down>", lambda _e: self._key_move(1))
        self.bind("<space>", self._key_space)
        self.bind("<FocusOut>", lambda _e: self._draw())
        restore_var.trace_add("write", lambda *_: self._draw())

    # ---- content -----------------------------------------------------------------
    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["surface"])
        self._draw()

    def set_rows(self, rows):
        self.rows, self.mode = list(rows), "rows"
        self.top, self.hover, self.focus_i = 0, None, 0
        self.status = {k: v for k, v in self.status.items() if any(r["iid"] == k for r in self.rows)}
        self._draw()
        self._ensure_anim()

    def set_empty(self, kind, title, body):
        self.rows, self.mode, self.empty, self.status = [], "empty", (kind, title, body), {}
        self._draw()

    def set_loading(self):
        self.rows, self.mode, self.status = [], "loading", {}
        self._draw()
        self._ensure_anim()

    def set_status(self, iid, kind=None, text=""):
        if kind:
            self.status[iid] = (kind, text)
        else:
            self.status.pop(iid, None)
        self._draw()
        self._ensure_anim()

    def clear_status(self):
        self.status = {}
        self._draw()

    # ---- animation (spinners, placeholder pulse) ---------------------------------
    def _ensure_anim(self, _next=False):
        need = self.mode == "loading" or any(k == "busy" for k, _t in self.status.values())
        if need and self._job is None and windows_animations_on():
            self._job = next_pulse(self) if _next else start_pulse(self)

    def _tick(self):
        self._job = None
        self.phase += pulse_step(self, 350)
        self._draw()
        self._ensure_anim(_next=True)

    # ---- drawing ------------------------------------------------------------------
    @staticmethod
    def _fit(text, font, maxw):
        """text, cut with an ellipsis to fit maxw pixels."""
        if maxw <= 0:
            return ""
        if font.measure(text) <= maxw:
            return text
        lo, hi = 0, len(text)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if font.measure(text[:mid].rstrip() + "…") <= maxw:
                lo = mid
            else:
                hi = mid - 1
        return text[:lo].rstrip() + "…"

    def _draw(self):
        self.delete("all")
        self._hits = []
        c = self.c
        w, h = self.winfo_width(), self.winfo_height()
        if not c or w < 40 or h < 40:
            return
        if self.mode == "rows":
            self._clamp()
            rh, hh = self.row_h, self.head_h
            first = int(self.top // rh)
            for i in range(first, min(len(self.rows), first + (h - hh) // rh + 2)):
                self._row(i, hh + i * rh - self.top, w)
            self._header(w)
            self._thumb(w, h)
        elif self.mode == "loading":
            for k in range(max(1, min(5, h // self.row_h))):
                self._skeleton(k, w)
        else:
            self._empty_state(w, h)

    def _row(self, i, y0, w):
        c, px, r = self.c, self.px, self.rows[i]
        surf = c["surface"]
        y1 = y0 + self.row_h
        cy = (y0 + y1) / 2
        sel = r["iid"] in self.app.selected
        if sel:
            bg = blend(surf, c["accent"], 0.10)
        elif i == self.hover and not self.app.busy:
            bg = blend(surf, c["text"], 0.04)
        else:
            bg = surf
        if bg != surf:
            self.create_rectangle(0, y0, w, y1, fill=bg, outline="")
        if i < len(self.rows) - 1:
            self.create_line(px(20), y1 - 1, w - px(20), y1 - 1, fill=blend(surf, c["border"], 0.7))
        if self.kb and i == self.focus_i and self.focus_get() is self:
            round_rect(self, px(4), y0 + px(3), w - px(4), y1 - px(3), px(8), fill="",
                       outline=c["accent"], width=1)
        x, rr = px(30), px(9)                                   # round tick
        if sel:
            self.create_oval(x - rr, cy - rr, x + rr, cy + rr, fill=c["accent"], outline=c["accent"])
            self.create_line(x - px(4), cy, x - px(1), cy + px(3), x + px(4.5), cy - px(3.5),
                             fill="#ffffff", width=max(2, px(2)), capstyle="round", joinstyle="round")
        else:
            self.create_oval(x - rr, cy - rr, x + rr, cy + rr, fill="",
                             outline=blend(surf, c["muted"], 0.6), width=max(1, px(1.5)))
        s, cx0 = px(38), px(54)                                 # class icon chip
        chip = blend(bg, c["accent"], 0.18) if sel else blend(bg, c["text"], 0.07)
        round_rect(self, cx0, cy - s / 2, cx0 + s, cy + s / 2, px(10), fill=chip, outline="")
        self._glyph(r["kind"], cx0 + s / 2, cy, c["accent"] if sel else c["muted"], chip)
        tx, right = cx0 + s + px(14), w - px(24)                # name, details, date and size
        room = right - px(220) - tx
        self.create_text(tx, cy - px(9), text=self._fit(r["name"], self.f_name, room), anchor="w",
                         font=self.f_name, fill=c["text"])
        self.create_text(tx, cy + px(11), text=self._fit(r["detail"], self.f_sub, room), anchor="w",
                         font=self.f_sub, fill=c["muted"])
        st = self.status.get(r["iid"])
        if st:
            self._status_pill(st, right, cy, bg)
        else:
            self.create_text(right, cy, text=r["size"], anchor="e", font=self.f_sub, fill=c["muted"])
            self.create_text(right - px(96), cy, text=r["date"], anchor="e", font=self.f_sub,
                             fill=c["muted"])

    def _status_pill(self, st, right, cy, bg):
        c, px = self.c, self.px
        kind, text = st
        col = {"busy": c["accent"], "ok": c["good"], "failed": c["bad"]}.get(kind, c["muted"])
        text = self._fit(text, self.f_head, px(180))
        ph = px(26)
        x1 = right
        x0 = x1 - self.f_head.measure(text) - px(42)
        round_rect(self, x0, cy - ph / 2, x1, cy + ph / 2, ph / 2, fill=blend(bg, col, 0.16), outline="")
        ix, lw, r = x0 + px(16), max(2, px(2)), px(5)
        if kind == "busy":
            self.create_arc(ix - r, cy - r, ix + r, cy + r, start=-self.phase * 2.5, extent=270,
                            style="arc", outline=col, width=lw)
        elif kind == "ok":
            self.create_line(ix - px(5), cy, ix - px(1.5), cy + px(3.5), ix + px(5), cy - px(4),
                             fill=col, width=lw, capstyle="round", joinstyle="round")
        else:
            self.create_line(ix - px(4), cy - px(4), ix + px(4), cy + px(4), fill=col, width=lw, capstyle="round")
            self.create_line(ix - px(4), cy + px(4), ix + px(4), cy - px(4), fill=col, width=lw, capstyle="round")
        self.create_text(ix + px(12), cy, text=text, anchor="w", font=self.f_head, fill=col)

    def _header(self, w):
        c, px, hh = self.c, self.px, self.head_h
        surf, busy = c["surface"], self.app.busy
        cy = hh / 2
        self.create_rectangle(0, 0, w, hh, fill=surf, outline="")
        self.create_line(0, hh - 1, w, hh - 1, fill=blend(surf, c["border"], 0.7))
        n = len(self.rows)
        k = sum(1 for r in self.rows if r["iid"] in self.app.selected)
        label = "Clear selection" if n and k == n else "Select all"
        x = px(20)
        self.create_text(x, cy, text=label, anchor="w", font=self.f_head,
                         fill=c["muted"] if busy else c["accent"])
        lw = self.f_head.measure(label)
        self._hits.append((x - px(6), 0, x + lw + px(6), hh, "all"))
        info = f"{k} of {n} selected" if k else f"{n} update{'s' if n != 1 else ''}"
        self.create_text(x + lw + px(12), cy, text="·   " + info, anchor="w", font=self.f_sub,
                         fill=c["muted"])
        on = bool(self.restore_var.get())                        # restore-point switch
        sw, sh = px(34), px(20)
        sx1 = w - px(22)
        sx0 = sx1 - sw
        track = c["accent"] if on else blend(surf, c["muted"], 0.40)
        if busy:
            track = blend(surf, track, 0.5)
        round_rect(self, sx0, cy - sh / 2, sx1, cy + sh / 2, sh / 2, fill=track, outline="")
        kr = sh / 2 - px(3)
        kx = sx1 - sh / 2 if on else sx0 + sh / 2
        self.create_oval(kx - kr, cy - kr, kx + kr, cy + kr, fill="#ffffff", outline="")
        label = "Create a restore point first"
        lx = sx0 - px(10)
        self.create_text(lx, cy, text=label, anchor="e", font=self.f_sub,
                         fill=c["muted"] if busy else c["text"])
        lx0 = lx - self.f_sub.measure(label)
        self._hits.append((lx0 - px(4), 0, sx1 + px(4), hh, "restore"))
        link = "Open System Restore"                               # the way back after a bad driver
        rx = lx0 - px(26)
        if rx - self.f_head.measure(link) > x + lw + px(12) + self.f_sub.measure("·   " + info) + px(20):
            self.create_text(rx, cy, text=link, anchor="e", font=self.f_head, fill=c["accent"])
            self.create_text(rx + px(13), cy, text="·", anchor="center", font=self.f_sub, fill=c["muted"])
            self._hits.append((rx - self.f_head.measure(link) - px(4), 0, rx + px(4), hh, "rstrui"))

    def _thumb(self, w, h):
        total, view = len(self.rows) * self.row_h, h - self.head_h
        if total <= view or view < 20:
            return
        px = self.px
        th = max(px(28), view * view / total)
        y0 = self.head_h + px(4) + (view - px(8) - th) * (self.top / (total - view))
        self.create_line(w - px(6), y0, w - px(6), y0 + th, width=max(3, px(4)), capstyle="round",
                         fill=blend(self.c["surface"], self.c["text"], 0.18))

    def _skeleton(self, k, w):
        c, px = self.c, self.px
        surf = c["surface"]
        y0 = px(8) + k * self.row_h
        cy = y0 + self.row_h / 2
        a = 0.05 + 0.04 * (0.5 + 0.5 * math.sin(self.phase * 0.012 - k * 0.7))
        col = blend(surf, c["text"], a)
        rr, s = px(9), px(38)
        self.create_oval(px(30) - rr, cy - rr, px(30) + rr, cy + rr, fill=col, outline="")
        round_rect(self, px(54), cy - s / 2, px(54) + s, cy + s / 2, px(10), fill=col, outline="")
        tx = px(106)
        for x1, y, hgt in ((tx + (w - tx) * (0.42 - 0.05 * (k % 3)), cy - px(9), px(10)),
                           (tx + (w - tx) * 0.24, cy + px(11), px(8)),
                           (w - px(24), cy, px(8))):
            x0 = w - px(80) if x1 == w - px(24) else tx
            round_rect(self, x0, y - hgt / 2, x1, y + hgt / 2, hgt / 2, fill=col, outline="")

    def _empty_state(self, w, h):
        c, px = self.c, self.px
        kind, title, body = self.empty
        surf = c["surface"]
        cy = h * 0.42
        s = px(52)
        col = {"check": c["good"], "alert": c["bad"]}.get(kind, c["muted"])
        round_rect(self, w / 2 - s / 2, cy - s - px(16), w / 2 + s / 2, cy - px(16), px(15),
                   fill=blend(surf, col, 0.12), outline="")
        draw_status_glyph(self, kind, w / 2, cy - px(16) - s / 2, col, px, self.phase)
        self.create_text(w / 2, cy + px(6), text=title, anchor="n", font=self.f_title, fill=c["text"])
        self.create_text(w / 2, cy + px(36), text=body, anchor="n", font=self.f_body, fill=c["muted"],
                         justify="center", width=min(w - px(80), px(480)))

    def _glyph(self, kind, cx, cy, col, bg):
        """Small line icon for a driver class (display, network, audio, storage...)."""
        px, k = self.px, kind.lower()
        lw = max(1, round(px(1.6)))
        if k in ("display", "monitor"):
            round_rect(self, cx - px(8), cy - px(7), cx + px(8), cy + px(4), px(2), fill=bg, outline=col, width=lw)
            self.create_line(cx, cy + px(4), cx, cy + px(7), fill=col, width=lw)
            self.create_line(cx - px(4), cy + px(8), cx + px(4), cy + px(8), fill=col, width=lw, capstyle="round")
        elif k == "network":
            bx, by = cx, cy + px(5)
            for rr in (px(5), px(10)):
                self.create_arc(bx - rr, by - rr, bx + rr, by + rr, start=45, extent=90, style="arc",
                                outline=col, width=lw)
            d = px(1.8)
            self.create_oval(bx - d, by - d, bx + d, by + d, fill=col, outline=col)
        elif k == "audio":
            self.create_polygon(cx - px(8), cy - px(3), cx - px(4), cy - px(3), cx + px(1), cy - px(7),
                                cx + px(1), cy + px(7), cx - px(4), cy + px(3), cx - px(8), cy + px(3),
                                fill=col, outline=col)
            for rr in (px(4), px(8)):
                self.create_arc(cx + px(1) - rr, cy - rr, cx + px(1) + rr, cy + rr, start=-45, extent=90,
                                style="arc", outline=col, width=lw)
        elif k == "storage":
            round_rect(self, cx - px(9), cy - px(5), cx + px(9), cy + px(5), px(2), fill=bg, outline=col, width=lw)
            d = px(1.5)
            self.create_oval(cx + px(5) - d, cy - d, cx + px(5) + d, cy + d, fill=col, outline=col)
            self.create_line(cx - px(5), cy, cx + px(1), cy, fill=col, width=lw, capstyle="round")
        elif k == "usb":
            self.create_line(cx, cy + px(7), cx, cy - px(6), fill=col, width=lw)
            self.create_polygon(cx - px(2.5), cy - px(5), cx + px(2.5), cy - px(5), cx, cy - px(9),
                                fill=col, outline=col)
            self.create_line(cx, cy + px(2), cx - px(5), cy - px(1), cx - px(5), cy - px(3), fill=col, width=lw)
            self.create_line(cx, cy + px(4), cx + px(5), cy + px(1), cx + px(5), cy - px(1), fill=col, width=lw)
            d = px(2.2)
            self.create_oval(cx - d, cy + px(7) - d, cx + d, cy + px(7) + d, fill=col, outline=col)
        elif k == "bluetooth":
            self.create_line(cx - px(5), cy - px(4), cx + px(4), cy + px(4), cx, cy + px(8), cx, cy - px(8),
                             cx + px(4), cy - px(4), cx - px(5), cy + px(4), fill=col, width=lw,
                             joinstyle="round", capstyle="round")
        elif k == "input":
            round_rect(self, cx - px(9), cy - px(6), cx + px(9), cy + px(6), px(2), fill=bg, outline=col, width=lw)
            for kx in (-5, -1.7, 1.7, 5):
                self.create_rectangle(cx + px(kx) - px(0.8), cy - px(2.6), cx + px(kx) + px(0.8),
                                      cy - px(1), fill=col, outline=col)
            self.create_line(cx - px(4), cy + px(2.5), cx + px(4), cy + px(2.5), fill=col, width=lw)
        elif k == "camera":
            round_rect(self, cx - px(8), cy - px(5), cx + px(8), cy + px(6), px(2), fill=bg, outline=col, width=lw)
            self.create_oval(cx - px(3), cy - px(2.5), cx + px(3), cy + px(3.5), outline=col, width=lw)
            self.create_rectangle(cx - px(3), cy - px(7.5), cx + px(2), cy - px(5), fill=col, outline=col)
        else:                                                    # chip, as in the sidebar
            SideNav._icon(self, "Drivers", cx, cy, col, bg)

    # ---- input --------------------------------------------------------------------
    def _clamp(self):
        view = self.winfo_height() - self.head_h
        self.top = min(max(0, self.top), max(0, len(self.rows) * self.row_h - view))

    def _row_at(self, y):
        if self.mode != "rows" or y < self.head_h:
            return None
        i = int((y - self.head_h + self.top) // self.row_h)
        return i if 0 <= i < len(self.rows) else None

    def _hit(self, x, y):
        return next((a for x0, y0, x1, y1, a in self._hits if x0 <= x <= x1 and y0 <= y <= y1), None)

    def _on_motion(self, e):
        i = self._row_at(e.y)
        clickable = not self.app.busy and (i is not None or self._hit(e.x, e.y))
        self.configure(cursor="hand2" if clickable else "")
        if i != self.hover:
            self.hover = i
            self._draw()

    def _on_leave(self, _e):
        if self.hover is not None:
            self.hover = None
            self._draw()

    def _on_click(self, e):
        self.focus_set()
        self.kb = False
        if self.app.busy:
            return
        hit = self._hit(e.x, e.y)
        if hit == "all":
            self.on_toggle_all()
        elif hit == "restore":
            self.restore_var.set(not self.restore_var.get())
        elif hit == "rstrui":
            open_system_restore(self)
        else:
            i = self._row_at(e.y)
            if i is not None:
                self.focus_i = i
                self.on_toggle(self.rows[i]["iid"])

    def _on_wheel(self, e):
        if self.mode != "rows":
            return
        self.top -= (e.delta / 120) * self.row_h
        self._clamp()
        self.hover = self._row_at(e.y)
        self._draw()

    def _key_move(self, d):
        if self.mode != "rows" or not self.rows:
            return "break"
        self.kb = True
        self.focus_i = max(0, min(len(self.rows) - 1, self.focus_i + d))
        view = self.winfo_height() - self.head_h
        y0 = self.focus_i * self.row_h
        if y0 < self.top:
            self.top = y0
        elif y0 + self.row_h > self.top + view:
            self.top = y0 + self.row_h - view
        self._draw()
        return "break"

    def _key_space(self, _e):
        if self.mode == "rows" and self.rows and not self.app.busy:
            self.kb = True
            self.on_toggle(self.rows[min(self.focus_i, len(self.rows) - 1)]["iid"])
        return "break"


class InstalledList(tk.Canvas):
    """Installed drivers grouped by class (Display, Network...), drawn on a canvas. Each
    group folds open and shut; set_query() narrows the list to matching drivers and opens
    every group that has one. Versions are in a fixed-width font so they line up."""

    def __init__(self, parent, app):
        super().__init__(parent, highlightthickness=0, bd=0, takefocus=1)
        self.app, self.px = app, app.px
        px = self.px
        self.c = None
        self.items = []              # dicts: name, provider, version, date, kind, hay
        self.query, self.open = "", set()
        self.lines, self.ys, self.total = [], [], 0
        self.mode, self.empty = "empty", ("search", "", "")
        self.top, self.hover, self.phase, self._job = 0, None, 0.0, None
        self.group_h, self.row_h = px(48), px(50)
        self.f_group = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_name = tkfont.Font(root=self, family=FONT, size=10)
        self.f_sub = tkfont.Font(root=self, family=FONT, size=9)
        self.f_mono = tkfont.Font(root=self, family="Consolas", size=9)
        self.f_title = tkfont.Font(root=self, family=HEAD, size=12, weight="bold")
        self.f_body = tkfont.Font(root=self, family=FONT, size=10)
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<MouseWheel>", self._on_wheel)

    _fit = staticmethod(DriverList._fit)
    _glyph = DriverList._glyph
    _skeleton = DriverList._skeleton
    _empty_state = DriverList._empty_state

    # ---- content -----------------------------------------------------------------
    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["surface"])
        self._draw()

    def set_items(self, items):
        self.items, self.mode, self.top = list(items), "rows", 0
        for it in self.items:
            it["hay"] = " ".join((it["name"], it["provider"], it["version"], it["kind"])).lower()
        self._rebuild()

    def set_empty(self, kind, title, body):
        self.items, self.mode, self.empty = [], "empty", (kind, title, body)
        self._rebuild()

    def set_loading(self):
        self.items, self.mode = [], "loading"
        self._rebuild()
        if self._job is None and windows_animations_on():
            self._job = start_pulse(self)

    def _tick(self):
        self._job = None
        if self.mode != "loading":
            return
        self.phase += pulse_step(self, 350)
        self._draw()
        self._job = next_pulse(self)

    def set_query(self, text):
        q = text.strip().lower()
        if q != self.query:
            self.query, self.top = q, 0
            self._rebuild()

    def groups(self):
        return sorted({it["kind"] for it in self.items}, key=str.lower)

    def all_open(self):
        return bool(self.items) and set(self.groups()) <= self.open

    def set_all_open(self, flag):
        self.open = set(self.groups()) if flag else set()
        self._rebuild()

    def _rebuild(self):
        """Work out the lines to show (group headers, and the rows of open groups)."""
        by_kind = {}
        for it in self.items:
            if not self.query or self.query in it["hay"]:
                by_kind.setdefault(it["kind"], []).append(it)
        lines = []
        for kind in sorted(by_kind, key=str.lower):
            opened = bool(self.query) or kind in self.open
            lines.append(("group", kind, len(by_kind[kind]), opened))
            if opened:
                lines += [("row", it, 0, False) for it in by_kind[kind]]
        self.lines, self.ys, y = lines, [], 0
        for ln in lines:
            self.ys.append(y)
            y += self.group_h if ln[0] == "group" else self.row_h
        self.total = y
        self._draw()

    # ---- drawing ------------------------------------------------------------------
    def _draw(self):
        self.delete("all")
        c = self.c
        w, h = self.winfo_width(), self.winfo_height()
        if not c or w < 40 or h < 40:
            return
        if self.mode == "loading":
            for k in range(max(1, min(6, h // self.row_h))):
                self._skeleton(k, w)
            return
        if self.mode != "rows":
            self._empty_state(w, h)
            return
        if not self.lines:
            self.empty = ("search", "No drivers match your search",
                          "Try part of the device name, the maker or the version number.")
            self._empty_state(w, h)
            return
        self._clamp()
        first = max(0, bisect.bisect_right(self.ys, self.top) - 1)
        for i in range(first, len(self.lines)):
            y0 = self.ys[i] - self.top
            if y0 > h:
                break
            if self.lines[i][0] == "group":
                self._group(i, y0, w)
            else:
                self._row(i, y0, w)
        self._thumb(w, h)

    def _group(self, i, y0, w):
        c, px = self.c, self.px
        _t, kind, count, opened = self.lines[i]
        surf = c["surface"]
        y1 = y0 + self.group_h
        cy = (y0 + y1) / 2
        bg = blend(surf, c["text"], 0.04) if i == self.hover else surf
        if bg != surf:
            self.create_rectangle(0, y0, w, y1, fill=bg, outline="")
        if i:
            self.create_line(0, y0, w, y0, fill=blend(surf, c["border"], 0.7))
        x, a, lw = px(28), px(4), max(2, px(2))                 # chevron: > closed, v open
        pts = ((x - a, cy - a / 2, x, cy + a / 2, x + a, cy - a / 2) if opened
               else (x - a / 2, cy - a, x + a / 2, cy, x - a / 2, cy + a))
        self.create_line(*pts, fill=c["muted"], width=lw, capstyle="round", joinstyle="round")
        s, cx0 = px(32), px(48)
        chip = blend(bg, c["text"], 0.07)
        round_rect(self, cx0, cy - s / 2, cx0 + s, cy + s / 2, px(9), fill=chip, outline="")
        self._glyph(kind, cx0 + s / 2, cy, c["muted"], chip)
        tx = cx0 + s + px(14)
        self.create_text(tx, cy, text=kind, anchor="w", font=self.f_group, fill=c["text"])
        self.create_text(tx + self.f_group.measure(kind) + px(10), cy, text=str(count), anchor="w",
                         font=self.f_sub, fill=c["muted"])

    def _row(self, i, y0, w):
        c, px = self.c, self.px
        it = self.lines[i][1]
        surf = c["surface"]
        y1 = y0 + self.row_h
        cy = (y0 + y1) / 2
        if i == self.hover:
            self.create_rectangle(0, y0, w, y1, fill=blend(surf, c["text"], 0.03), outline="")
        if i + 1 < len(self.lines) and self.lines[i + 1][0] == "row":
            self.create_line(px(94), y1 - 1, w - px(20), y1 - 1, fill=blend(surf, c["border"], 0.5))
        x, right = px(94), w - px(24)
        vx = right - px(120)                                      # versions end here; dates after
        room = vx - px(170) - x
        self.create_text(x, cy - px(8), text=self._fit(it["name"], self.f_name, room), anchor="w",
                         font=self.f_name, fill=c["text"])
        self.create_text(x, cy + px(10), text=self._fit(it["provider"], self.f_sub, room), anchor="w",
                         font=self.f_sub, fill=c["muted"])
        self.create_text(vx, cy, text=self._fit(it["version"], self.f_mono, px(160)), anchor="e",
                         font=self.f_mono, fill=blend(c["muted"], c["text"], 0.35))
        self.create_text(right, cy, text=it["date"], anchor="e", font=self.f_sub, fill=c["muted"])

    def _thumb(self, w, h):
        if self.total <= h or h < 20:
            return
        px = self.px
        th = max(px(28), h * h / self.total)
        y0 = px(4) + (h - px(8) - th) * (self.top / (self.total - h))
        self.create_line(w - px(6), y0, w - px(6), y0 + th, width=max(3, px(4)), capstyle="round",
                         fill=blend(self.c["surface"], self.c["text"], 0.18))

    # ---- input --------------------------------------------------------------------
    def _clamp(self):
        self.top = min(max(0, self.top), max(0, self.total - self.winfo_height()))

    def _line_at(self, y):
        if self.mode != "rows" or not self.lines:
            return None
        i = bisect.bisect_right(self.ys, y + self.top) - 1
        return i if 0 <= i < len(self.lines) and y + self.top < self.total else None

    def _on_motion(self, e):
        i = self._line_at(e.y)
        is_group = i is not None and self.lines[i][0] == "group" and not self.query
        self.configure(cursor="hand2" if is_group else "")
        if i != self.hover:
            self.hover = i
            self._draw()

    def _on_leave(self, _e):
        if self.hover is not None:
            self.hover = None
            self._draw()

    def _on_click(self, e):
        self.focus_set()
        i = self._line_at(e.y)
        if i is None or self.lines[i][0] != "group" or self.query:
            return
        kind = self.lines[i][1]
        self.open ^= {kind}
        self._rebuild()
        self.app._inst_sync_toggle()

    def _on_wheel(self, e):
        if self.mode != "rows":
            return
        self.top -= (e.delta / 120) * self.row_h * 1.5
        self._clamp()
        self.hover = self._line_at(e.y)
        self._draw()


class IntelCompare(tk.Canvas):
    """Top of the Intel Wi-Fi tab: the adapter's name with a status pill, and the installed
    driver next to Intel's latest package. show() takes a dict: title, sub, pill (text, kind)
    or None, boxes [(caption, value, note), (caption, value, note)] or None, hot (newer)."""

    def __init__(self, parent, px):
        super().__init__(parent, height=px(178), highlightthickness=0, bd=0)
        self.px, self.c, self.data = px, None, None
        self.f_name = tkfont.Font(root=self, family=HEAD, size=13, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=9)
        self.f_cap = tkfont.Font(root=self, family=HEAD, size=9, weight="bold")
        self.f_ver = tkfont.Font(root=self, family=HEAD, size=20, weight="bold")
        self.bind("<Configure>", lambda _e: self._draw())

    def set_colors(self, c):
        self.c = c
        self.configure(bg=c["surface"])
        self._draw()

    def show(self, data):
        self.data = data
        self.configure(height=self.px(178) if data.get("boxes") else self.px(64))
        self._draw()

    def _draw(self):
        self.delete("all")
        c, d, px = self.c, self.data, self.px
        w = self.winfo_width()
        if not c or not d or w < 40:
            return
        surf = c["surface"]
        pill = d.get("pill")
        pw = 0
        if pill:                                                  # status pill, top right
            text, kind = pill
            col = c.get(kind, c["muted"]) if kind else c["muted"]
            pw = self.f_cap.measure(text) + px(28)
            ph = px(26)
            round_rect(self, w - pw, px(6), w, px(6) + ph, ph / 2, fill=blend(surf, col, 0.16), outline="")
            self.create_text(w - pw / 2, px(6) + ph / 2, text=text, font=self.f_cap, fill=col)
        room = w - pw - px(16)
        self.create_text(0, px(4), text=DriverList._fit(d["title"], self.f_name, room), anchor="nw",
                         font=self.f_name, fill=c["text"])
        self.create_text(0, px(36), text=DriverList._fit(d["sub"], self.f_sub, room), anchor="nw",
                         font=self.f_sub, fill=c["muted"])
        boxes = d.get("boxes")
        if not boxes:
            return
        y0, bh, gap = px(72), px(98), px(56)
        bw = min(px(320), (w - gap) / 2)
        for k, (cap, value, note) in enumerate(boxes):
            x0 = k * (bw + gap)
            round_rect(self, x0, y0, x0 + bw, y0 + bh, px(12), fill=blend(surf, c["text"], 0.045), outline="")
            self.create_text(x0 + px(18), y0 + px(18), text=cap, anchor="w", font=self.f_cap, fill=c["muted"])
            col = c["warn"] if (k == 1 and d.get("hot")) else c["text"]
            self.create_text(x0 + px(18), y0 + px(50), text=DriverList._fit(value, self.f_ver, bw - px(36)),
                             anchor="w", font=self.f_ver, fill=col)
            self.create_text(x0 + px(18), y0 + px(80), text=DriverList._fit(note, self.f_sub, bw - px(36)),
                             anchor="w", font=self.f_sub, fill=c["muted"])
        ax, cy, a = bw + gap / 2, y0 + bh / 2, px(6)               # arrow between the boxes
        self.create_line(ax - a / 1.5, cy - a, ax + a / 1.5, cy, ax - a / 1.5, cy + a, fill=c["muted"],
                         width=max(2, px(2)), capstyle="round", joinstyle="round")


class NotificationPanel(tk.Canvas):
    """Drop-down under the bell: one row per thing that needs attention (status, details,
    when it was checked); clicking a row opens its page. Closes on a second bell click, a
    click anywhere else, Esc, or when the window moves."""

    _icon = SideNav._icon
    KEY = "#ff00fe"                                      # see-through colour for the round corners

    def __init__(self, app, bell, items, last_text, on_check, check_enabled, on_close):
        self.app, self.px, self.bell = app, app.px, bell
        self.items, self.last_text = items, last_text
        self.on_check, self.check_enabled, self.on_close = on_check, check_enabled, on_close
        self.f_small = (FONT, 8, "bold")
        self.hover = None
        self._hits = []                                  # (y0, y1, action) per clickable row
        self.closed = False
        self.win = tk.Toplevel(app)
        self.win.withdraw()
        self.win.overrideredirect(True)
        self.win.configure(bg=self.KEY)
        try:
            self.win.attributes("-transparentcolor", self.KEY)
            self.win.attributes("-topmost", True)
        except tk.TclError:
            pass
        self.W = app.px(410)
        self.scroll = self.max_scroll = 0
        super().__init__(self.win, width=self.W, height=app.px(200), bg=self.KEY, highlightthickness=0, bd=0)
        self.pack()
        x = bell.winfo_rootx() + bell.winfo_width() - self.W
        x = max(app.winfo_rootx() + app.px(8), x)
        y = bell.winfo_rooty() + bell.winfo_height() + app.px(4)
        room = app.winfo_rooty() + app.winfo_height() - app.px(12) - y      # stay inside the window
        h = min(self._draw(measure=True), max(app.px(220), room))
        self.configure(height=h)
        self._draw()
        # Open animation: fade in while gliding down into place, fast then settling.
        self._x, self._y, self._slide = int(x), int(y), app.px(12)
        self._alpha(0.0)
        self.win.geometry(f"{self.W}x{h}+{self._x}+{self._y - self._slide}")
        self.win.deiconify()
        self.win.lift()
        self.win.focus_force()
        self._tween(self.OPEN_MS, lambda e: self._frame(e, e), ease=lambda k: 1 - (1 - k) ** 3)
        self.bind("<Motion>", self._motion)
        self.bind("<Enter>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)
        self.bind("<MouseWheel>", self._wheel)
        self.win.bind("<Escape>", lambda _e: self.close())
        self._origin = (app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height())
        self._started = time.time()
        self.after(100, self._watch)

    # ---- closing -------------------------------------------------------------------
    def _watch(self):
        """Close once focus leaves the panel (a click elsewhere, another app) or the main
        window moves, resizes or is minimised."""
        if self.closed:
            return
        app = self.app
        try:
            focus = app.focus_get()
        except (tk.TclError, KeyError):
            focus = None
        moved = (app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height()) != self._origin
        lost = focus not in (self, self.win) and time.time() - self._started > 0.4
        if moved or lost or not app.winfo_viewable():
            self.close()
            return
        self._hover_from_pointer()
        self.after(100, self._watch)

    def _hover_from_pointer(self):
        """Highlight the row under the pointer even when Windows sends no mouse-move (the
        first move into a freshly shown panel can be missed, or the panel opens under it)."""
        try:
            x, y = self.winfo_pointerxy()
            x, y = x - self.winfo_rootx(), y - self.winfo_rooty()
        except tk.TclError:
            return
        inside = 0 <= x < self.winfo_width() and 0 <= y < self.winfo_height()
        self._set_hover(self._row_at(y) if inside else None)

    def close(self):
        """Close at once for the app (the bell can open a new panel straight away), while this
        one fades out drifting slightly up, then is destroyed."""
        if self.closed:
            return
        self.closed = True
        self.on_close()
        try:
            self.configure(cursor="")
            self._tween(self.CLOSE_MS, lambda e: self._frame(1 - e, 1 - e * 0.5),
                        ease=lambda k: k * k, done=self._destroy)
        except tk.TclError:
            self._destroy()

    def _destroy(self):
        try:
            self.win.destroy()
        except tk.TclError:
            pass

    # ---- animation -----------------------------------------------------------------
    OPEN_MS, CLOSE_MS, FRAME_MS = 220, 140, 16

    def _alpha(self, a):
        try:
            self.win.attributes("-alpha", max(0.0, min(1.0, a)))
        except tk.TclError:
            pass

    def _frame(self, opacity, settle):
        """One animation frame: opacity 0-1, settle 0 (lifted by _slide) to 1 (in place)."""
        self._alpha(opacity)
        self.win.geometry(f"+{self._x}+{int(round(self._y - self._slide * (1 - settle)))}")

    def _tween(self, ms, frame, ease, done=None):
        """Call frame(eased progress) about every FRAME_MS until ms have passed. Timed by the
        clock, so a slow frame skips ahead instead of stretching the animation."""
        t0 = time.perf_counter()

        def step():
            try:
                k = min(1.0, (time.perf_counter() - t0) * 1000 / ms)
                frame(ease(k))
                if k < 1.0:
                    self.win.after(frame_delay(t0, self.FRAME_MS), step)
                elif done:
                    done()
            except tk.TclError:                          # window already gone
                pass
        step()

    # ---- mouse ---------------------------------------------------------------------
    def _row_at(self, y):
        for i, (a, b, _act) in enumerate(self._hits):
            if a <= y < b:
                return i
        return None

    def _set_hover(self, i):
        if i != self.hover and not self.closed:
            self.hover = i
            self.configure(cursor="hand2" if i is not None else "")
            self._draw()

    def _motion(self, e):
        self._set_hover(self._row_at(e.y))

    def _click(self, e):
        i = self._row_at(e.y) if not self.closed else None   # fading out: no more clicks
        if i is None:
            return
        action = self._hits[i][2]
        self.close()
        if action:
            action()

    # ---- drawing -------------------------------------------------------------------
    def _lh(self, font):
        cache = self.__dict__.setdefault("_lh_cache", {})
        if font not in cache:
            cache[font] = tkfont.Font(root=self, font=font).metrics("linespace")
        return cache[font]

    def _draw(self, measure=False):
        """Draw the panel and return the height it wants. The rows scroll (mouse wheel) when
        they don't fit under the header and above the footer; those stay in place."""
        c, px, W = self.app.c, self.px, self.W
        self.delete("all")
        H = int(self.cget("height"))
        pad = px(20)
        f_title, f_sub = (HEAD, 12, "bold"), (FONT, 9)
        head_h = px(16) + self._lh(f_title) + px(2) + self._lh(f_sub) + px(12)
        foot_btn = max(px(36), self._lh((HEAD, 10, "bold")) + px(10))
        foot_h = px(10) + foot_btn + px(12)
        view_top, view_bot = head_h, H - foot_h
        self._hits = []
        panel_bg = self.create_rectangle(0, 0, W, H, fill=c["surface"], outline="")

        # ---- rows (drawn first; the header and footer are painted over anything scrolled) ----
        y = head_h + px(4) - self.scroll
        n = len(self.items)
        if not self.items:
            cy = y + px(36)
            col = c["good"]
            self.create_oval(W / 2 - px(20), cy - px(20), W / 2 + px(20), cy + px(20),
                             fill=blend(c["surface"], col, 0.16), outline="")
            self.create_line(W / 2 - px(8), cy, W / 2 - px(2), cy + px(6), W / 2 + px(9), cy - px(6),
                             fill=col, width=max(2, px(3)), capstyle="round", joinstyle="round")
            y = cy + px(30)
            self.create_text(W / 2, y + self._lh((HEAD, 11, "bold")) / 2, text="You're all caught up",
                             fill=c["text"], font=(HEAD, 11, "bold"))
            y += self._lh((HEAD, 11, "bold"))
            self.create_text(W / 2, y + self._lh(f_sub) / 2, text="Nothing needs your attention right now.",
                             fill=c["muted"], font=f_sub)
            y += self._lh(f_sub) + px(16)
        tile = px(40)
        tx = pad - px(4)
        lx = tx + tile + px(14)
        text_w = W - lx - px(40)
        for i, it in enumerate(self.items):
            y0 = y
            col = c.get(it["kind"], c["muted"])
            ty = y0 + px(10)
            last = self.create_text(lx, ty, text=it["title"], anchor="nw", fill=c["text"], font=(HEAD, 10, "bold"))
            for text, fg, font in ((it["sub"], col, (FONT, 9, "bold")), (it.get("detail"), c["muted"], f_sub)):
                if text:
                    last = self.create_text(lx, self.bbox(last)[3], text=text, anchor="nw", fill=fg,
                                            font=font, width=text_w)
            y1 = max(self.bbox(last)[3] + px(10), y0 + tile + px(14))
            cy = (y0 + y1) / 2
            if i == self.hover:
                # Row under the pointer: accent tint plus a bar on the left, behind the row's text.
                hl = round_rect(self, px(8), y0 + px(3), W - px(14), y1 - px(3), px(12),
                                fill=blend(c["surface"], c["accent"], 0.12), outline="")
                bar = round_rect(self, px(8), y0 + px(12), px(12), y1 - px(12), px(2),
                                 fill=c["accent"], outline="")
                for item in (bar, hl):
                    self.tag_raise(item, panel_bg)              # just above the panel background
            tint = blend(c["surface"], col, 0.16)
            round_rect(self, tx, cy - tile / 2, tx + tile, cy + tile / 2, px(10), fill=tint, outline="")
            self._icon(it["icon"], tx + tile / 2, cy, col, tint)
            cx = W - px(26)
            self.create_line(cx - px(4), cy - px(6), cx + px(2), cy, cx - px(4), cy + px(6),
                             fill=c["muted"], width=max(2, px(2)), capstyle="round", joinstyle="round")
            vis0, vis1 = max(y0, view_top), min(y1, view_bot)
            if vis1 > vis0:                                  # only the visible part is clickable
                self._hits.append((vis0, vis1, it["open"]))
            if i < n - 1:
                self.create_line(lx, y1, W - pad, y1, fill=blend(c["surface"], c["border"], 0.6))
            y = y1
        content_h = y + self.scroll - head_h + px(4)
        self.max_scroll = max(0, content_h - (view_bot - view_top))

        # ---- header (covers rows scrolled up under it) ----
        self.create_rectangle(0, 0, W, head_h, fill=c["surface"], outline="")
        y = px(16)
        t = self.create_text(pad, y + self._lh(f_title) / 2, text="Notifications", anchor="w",
                             fill=c["text"], font=f_title)
        if n:
            b = self.bbox(t)
            pill = self.create_text(b[2] + px(18), y + self._lh(f_title) / 2, text=str(n), fill="#ffffff",
                                    font=(HEAD, 9, "bold"))
            pb = self.bbox(pill)
            round_rect(self, pb[0] - px(8), pb[1] - px(1), pb[2] + px(8), pb[3] + px(1), px(9),
                       fill=c["bad"], outline="")
            self.tag_raise(pill)
        y += self._lh(f_title) + px(2)
        self.create_text(pad, y + self._lh(f_sub) / 2, text=self.last_text, anchor="w", fill=c["muted"], font=f_sub)
        self.create_line(px(1), head_h, W - px(1), head_h, fill=c["border"])

        # ---- footer: run every check again ----
        self.create_rectangle(0, view_bot, W, H, fill=c["surface"], outline="")
        self.create_line(px(1), view_bot, W - px(1), view_bot, fill=c["border"])
        fy0 = view_bot + px(10)
        fy1 = fy0 + foot_btn
        if len(self._hits) == self.hover and self.check_enabled:
            round_rect(self, pad, fy0, W - pad, fy1, px(10), fill=blend(c["surface"], c["accent"], 0.12), outline="")
        self.create_text(W / 2, (fy0 + fy1) / 2,
                         text="Check everything" if self.check_enabled else "Checking…",
                         fill=c["accent"] if self.check_enabled else c["muted"], font=(HEAD, 10, "bold"))
        self._hits.append((fy0, fy1, self.on_check if self.check_enabled else None))

        # ---- rounded corners (see-through outside them) and the border, on top of everything ----
        r, x1, y1 = px(16), W - 1, H - 1
        _corner_masks(self, 0, 0, x1, y1, r, self.KEY)
        for ax, ay, start in ((0, 0, 90), (x1 - 2 * r, 0, 0), (x1 - 2 * r, y1 - 2 * r, 270), (0, y1 - 2 * r, 180)):
            self.create_arc(ax, ay, ax + 2 * r, ay + 2 * r, start=start, extent=90, style="arc", outline=c["border"])
        for pts in ((r, 0, x1 - r, 0), (x1, r, x1, y1 - r), (r, y1, x1 - r, y1), (0, r, 0, y1 - r)):
            self.create_line(*pts, fill=c["border"])

        # ---- scroll indicator ----
        if self.max_scroll > 0 and not measure:
            track = view_bot - view_top - px(12)
            thumb = max(px(24), track * (view_bot - view_top) / content_h)
            t0 = view_top + px(6) + (track - thumb) * self.scroll / self.max_scroll
            self.create_line(W - px(7), t0, W - px(7), t0 + thumb, fill=blend(c["surface"], c["muted"], 0.5),
                             width=max(3, px(4)), capstyle="round")
        return int(head_h + content_h + foot_h)

    def _wheel(self, e):
        if self.max_scroll <= 0 or self.closed:
            return
        self.scroll = max(0, min(self.max_scroll, self.scroll - (e.delta / 120) * self.px(48)))
        self._draw()
        self._motion(e)


def health_score(res, drives, alerts=0, now=None):
    """PC health 0-100 from the saved check results, the drives and live alerts.
    Returns (score or None when nothing was checked yet, [(points lost, why, page key)])."""
    now = now or time.time()
    if not res:
        return None, []
    lost = []

    def take(pts, why, page):
        if pts > 0:
            lost.append((int(round(pts)), why, page))

    def upd(keys):
        return sum(res[k].get("updates", 0) for k in keys if k in res)

    n = upd(["drivers"])
    take(min(25, 6 * n), f"{n} driver update{'s' if n != 1 else ''} waiting", "drivers")
    n = upd(["pkg:Programs"])
    take(min(15, 2 * n), f"{n} program update{'s' if n != 1 else ''} waiting", "programs")
    n = upd(DASH_RUNTIME_KEYS)
    take(min(10, 2 * n), f"{n} runtime update{'s' if n != 1 else ''} waiting", "runtimes")
    failed = sum(1 for r in res.values() if r.get("err"))
    take(5 * failed, f"{failed} check{'s' if failed != 1 else ''} failed", "dashboard")
    st = res.get("startup", {})
    n = st.get("unverified", 0)
    take(min(10, 3 * n), f"{n} startup app{'s' if n != 1 else ''} not verified", "startup")
    if st.get("enabled", 0) > 15:
        take(5, f"{st['enabled']} apps start with Windows", "startup")
    b = res.get("cleaner", {}).get("bytes", 0)
    take(10 if b >= 5 << 30 else 5 if b >= 1 << 30 else 0, f"{fmt_bytes(b)} of clutter", "cleaner")
    full = [d for d in drives if d["pct"] >= 90 and not d.get("removable")]
    take(min(25, sum(12 if d["pct"] >= 95 else 8 for d in full)),
         f"{len(full)} drive{'s' if len(full) != 1 else ''} almost full", "cleaner")
    take(min(15, 5 * alerts), f"{alerts} live alert{'s' if alerts != 1 else ''}", "monitor")
    last = max((r.get("at", 0) for r in res.values()), default=0)
    days = (now - last) / 86400
    take(10 if days > 14 else 5 if days > 7 else 0, f"Last check {int(days)} days ago", "dashboard")
    lost.sort(key=lambda x: -x[0])
    return max(0, 100 - sum(p for p, _w, _k in lost)), lost


def health_word(score):
    return ("Not checked" if score is None else "Excellent" if score >= 90 else "Good" if score >= 75
            else "Fair" if score >= 55 else "Needs care")


class HealthRing(tk.Canvas):
    """PC health score as a ring in the Dashboard header; click for what lowers it."""

    def __init__(self, parent, app, command):
        self.app, self.px = app, app.px
        s = app.px(64)
        super().__init__(parent, width=s, height=s, highlightthickness=0, bd=0, cursor="hand2")
        self.score = None
        self.bind("<Button-1>", lambda e: command(e))
        self.bind("<Configure>", lambda _e: self.redraw())

    def set(self, score):
        if score != self.score:
            self.score = score
            self.redraw()

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.px
        self.delete("all")
        self.configure(bg=c["surface"])
        s = px(64)
        wd = px(6)
        r = s / 2 - wd / 2 - 1
        cx = cy = s / 2
        sc = self.score
        col = c["muted"] if sc is None else c["good"] if sc >= 75 else c["warn"] if sc >= 55 else c["bad"]
        self.create_oval(cx - r, cy - r, cx + r, cy + r, outline=blend(c["surface"], c["text"], 0.08), width=wd)
        if sc:
            ext = 359.9 * sc / 100
            self.create_arc(cx - r, cy - r, cx + r, cy + r, start=90, extent=-ext, style="arc", outline=col, width=wd)
            for ang in (90, 90 - ext):                       # round ends
                a = math.radians(ang)
                x, y = cx + r * math.cos(a), cy - r * math.sin(a)
                self.create_oval(x - wd / 2, y - wd / 2, x + wd / 2, y + wd / 2, fill=col, outline="")
        self.create_text(cx, cy - px(5), text="-" if sc is None else str(sc), fill=c["text"], font=(HEAD, 14, "bold"))
        self.create_text(cx, cy + px(13), text="HEALTH", fill=c["muted"], font=(FONT, 6, "bold"))


class BellButton(tk.Canvas):
    """Round bell with a red count badge (things that need attention)."""

    def __init__(self, parent, app, command):
        self.app, self.px = app, app.px
        size = app.px(44)
        super().__init__(parent, width=size + app.px(8), height=size + app.px(4), highlightthickness=0, bd=0, cursor="hand2")
        self.count = 0
        self.angle = self.clapper = 0.0                  # swing in degrees while ringing
        self._ring_job = None
        self.bind("<Button-1>", lambda _e: command())
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_count(self, n):
        self.count = n
        self.redraw()

    RING_MS = 650

    def ring(self):
        """Swing the bell from its top like it is ringing: a damped back-and-forth, with the
        clapper trailing a little behind."""
        if self._ring_job is not None:
            self.after_cancel(self._ring_job)
        t0 = time.perf_counter()

        def step():
            self._ring_job = None
            t = (time.perf_counter() - t0) * 1000 / self.RING_MS
            if t >= 1.0:
                self.angle = self.clapper = 0.0
                self.redraw()
                return
            decay = (1 - t) ** 2
            self.angle = 16 * decay * math.sin(2 * math.pi * 2.5 * t)
            self.clapper = 22 * decay * math.sin(2 * math.pi * 2.5 * t - 0.9)
            self.redraw()
            self._ring_job = self.after(frame_delay(t0, NotificationPanel.FRAME_MS), step)
        step()

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.px
        self.delete("all")
        self.configure(bg=c["surface"])                  # it sits in the Dashboard's header card
        s = px(44)
        cx, cy = s / 2 + px(2), s / 2 + px(3)
        field = blend(c["surface"], c["text"], 0.05)
        self.create_oval(cx - s / 2 + 1, cy - s / 2 + 1, cx + s / 2 - 1, cy + s / 2 - 1, fill=field, outline=field)
        col = c["text"]
        # Bell outline as points (so it can swing): dome, sides, flared foot. Rotated about
        # the top of the dome by self.angle; the clapper hangs from there by self.clapper.
        piv_x, piv_y = cx, cy - px(9)

        def rot(x, y, deg):
            a = math.radians(deg)
            dx, dy = x - piv_x, y - piv_y
            return piv_x + dx * math.cos(a) - dy * math.sin(a), piv_y + dx * math.sin(a) + dy * math.cos(a)

        pts = [(cx + px(7), cy - px(1)), (cx + px(7), cy + px(4)), (cx + px(9), cy + px(6)),
               (cx - px(9), cy + px(6)), (cx - px(7), cy + px(4)), (cx - px(7), cy - px(1))]
        pts += [(cx - px(7) * math.cos(math.radians(a)), cy - px(1) - px(8) * math.sin(math.radians(a)))
                for a in range(0, 181, 15)]               # dome, left to right
        flat = [v for p in pts for v in rot(*p, self.angle)]
        self.create_line(*flat, fill=col, width=max(2, px(2)), joinstyle="round", capstyle="round")
        kx, ky = rot(cx, cy + px(9), self.clapper)
        self.create_oval(kx - px(2.5), ky - px(2), kx + px(2.5), ky + px(2), fill=col, outline="")
        if self.count:
            bx, by, r = cx + px(12), cy - px(12), px(9)
            self.create_oval(bx - r, by - r, bx + r, by + r, fill=c["bad"], outline=c["surface"], width=px(2))
            self.create_text(bx, by, text=str(min(self.count, 9)), fill="#ffffff", font=(HEAD, 8, "bold"))


PAGE_KEYWORDS = {         # extra words the Dashboard's search finds each page by
    "Welcome": "start get started begin cards optimization optimize speed boost faster",
    "Dashboard": "home overview summary",
    "Drivers": "driver windows update hardware wifi wi-fi intel nvidia amd realtek bluetooth audio graphics",
    "Programs": "apps applications software winget update upgrade",
    "Python": "pip",
    "VC++": "visual c++ redistributable vcredist msvc runtime",
    ".NET": "dotnet runtime sdk framework",
    "Cleanup": "clean cleaner junk temp cache disk space free recycle bin cookies",
    "Uninstaller": "uninstall remove delete apps programs",
    "Shutdown Scheduler": "shutdown timer schedule turn off power",
    "Startup Apps": "startup boot autostart login",
    "Monitor": "cpu memory ram disk network temperature performance usage",
    "Settings": "theme dark light glass blur appearance about",
}


class SearchResults(tk.Canvas):
    """The Dashboard search's drop-down: matching pages with their sidebar icons. Hover or
    use the arrow keys to pick one; click or Enter opens it."""

    _icon = SideNav._icon

    def __init__(self, parent, app, on_pick):
        super().__init__(parent, highlightthickness=0, bd=0)
        self.app, self.px, self.on_pick = app, app.px, on_pick
        self.f_small = tkfont.Font(root=self, family=HEAD, size=8, weight="bold")    # used by the icons
        self.f_name = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=8)
        self.items, self.sel, self.row_h = [], 0, app.px(46)
        self.bind("<Motion>", self._motion)
        self.bind("<Button-1>", self._click)

    def height_for(self, n):
        return max(1, n) * self.row_h + self.px(14)

    def show(self, items):
        self.items, self.sel = items, 0
        self.configure(height=self.height_for(len(items)))
        self._draw()

    def move(self, d):
        if self.items:
            self.sel = (self.sel + d) % len(self.items)
            self._draw()

    def pick(self, i=None):
        i = self.sel if i is None else i
        if 0 <= i < len(self.items):
            self.on_pick(self.items[i])

    def _row(self, y):
        i = int((y - self.px(7)) // self.row_h)
        return i if 0 <= i < len(self.items) else None

    def _motion(self, e):
        i = self._row(e.y)
        self.configure(cursor="hand2" if i is not None else "")
        if i is not None and i != self.sel:
            self.sel = i
            self._draw()

    def _click(self, e):
        i = self._row(e.y)
        if i is not None:
            self.pick(i)

    def _draw(self):
        self.delete("all")
        c, px = self.app.c, self.px
        w, h = self.winfo_width(), int(float(self.cget("height")))
        bg = c["bg"]
        self.configure(bg=bg)
        round_rect(self, px(2), px(4), w - 1, h - 1, px(14), fill=blend(bg, "#000000", 0.12), outline="")
        round_rect(self, 1, 1, w - px(3), h - px(4), px(14), fill=c["surface"],
                   outline=blend(c["surface"], c["border"], 1.0))
        if not self.items:
            self.create_text(w / 2, h / 2 - px(2), text="No pages match", fill=c["muted"], font=self.f_sub)
            return
        for i, it in enumerate(self.items):
            y0 = px(7) + i * self.row_h
            cy = y0 + self.row_h / 2
            if i == self.sel:
                round_rect(self, px(8), y0 + px(2), w - px(11), y0 + self.row_h - px(2), px(10),
                           fill=blend(c["surface"], c["accent"], 0.10), outline="")
            tile = px(30)
            tint = blend(c["surface"], c["accent"], 0.14)
            round_rect(self, px(18), cy - tile / 2, px(18) + tile, cy + tile / 2, px(8), fill=tint, outline="")
            self._icon(it["icon"], px(18) + tile / 2, cy, c["accent"], tint)
            self.create_text(px(60), cy - px(8), text=it["label"], anchor="w", fill=c["text"], font=self.f_name)
            self.create_text(px(60), cy + px(10), text=it["sub"], anchor="w", fill=c["muted"], font=self.f_sub)


def palette_items(app, q):
    """What the command palette offers for query q: actions first, then pages, each matching
    every word of q (everything when q is empty)."""
    def page(label):
        for t in app.top_nb.tabs():
            if app.top_nb.tab(t, "text") == label:
                return app.nametowidget(t)

    def go(label, then=None):
        def run():
            w = page(label)
            if w is not None:
                app.show_page(w)
            if then:
                app.after(120, then)                  # once the page is in
        return run

    def pkg(label):
        return next((t for t in app.pkg_tabs if t.label == label), None)

    other = "light" if app.theme == "dark" else "dark"
    acts = [
        ("Scan drivers", "Drivers · look for newer drivers", "Drivers",
         go("Drivers", app.start_scan), "scan drivers check update windows"),
        ("Check everything", "Dashboard · run every check at once", "Dashboard",
         go("Dashboard", app.dashboard.check_all), "check everything all scan dashboard"),
        ("Check app updates", "Programs · newer versions of your apps", "Programs",
         go("Programs", lambda: pkg("Programs") and pkg("Programs").start_check()), "programs apps winget updates check"),
        ("Find junk to clean", "Cleanup · temp files, caches and the Recycle Bin", "Cleanup",
         lambda: (app.show_page(app.cleaner), app.after(120, app.cleaner.start_analyze)),
         "clean quick temp cache junk recycle"),
        ("Scan startup apps", "Startup Apps · what runs when you sign in", "Startup Apps",
         go("Startup Apps", app.startup.start_scan), "startup apps boot sign in scan"),
        (f"Switch to {other} theme", "Settings · appearance", "Settings",
         lambda: app.set_theme(other), f"theme {other} dark light appearance mode"),
        ("Open System Restore", "Windows · go back to a restore point", "Drivers",
         lambda: open_system_restore(app), "system restore rollback restore point undo driver"),
        ("Activity history", "Everything this app changed, with Undo", "Dashboard",
         app.show_history, "history activity log undo changes recent revert"),
        ("Check for app updates of PRO Driver Updater", "Settings · About", "Settings",
         go("Settings", lambda: app.settings_tab.update_panel.check()), "update pro driver updater version about new"),
    ]
    items: "list[dict[str, typing.Any]]" = [dict(label=a, sub=s, icon=i, run=r, words=f"{a} {w}".lower())
                                            for a, s, i, r, w in acts]
    for t in app.top_nb.tabs():
        label = app.top_nb.tab(t, "text")
        items.append(dict(label=label, sub="Page", icon=label, run=go(label),
                          words=f"{label} {PAGE_KEYWORDS.get(label, '')}".lower()))
    items += [dict(label="Quick clean", sub="Cleanup · clear temp files and caches", icon="Cleanup",
                   run=lambda: app.show_page(app.cleaner), words="quick clean temp cache cookies recycle bin cleaner"),
              dict(label="Deep scan", sub="Cleanup · find clutter on your drives", icon="Junk",
                   run=lambda: app.show_page(app.junk), words="deep scan junk duplicates installers leftovers large files")]
    words = q.lower().split()
    hits = [it for it in items if all(wd in it["words"] for wd in words)]
    if q:
        hits.sort(key=lambda it: not str(it["label"]).lower().startswith(q.lower()))    # stable: actions stay first
    return hits[:8]


class CommandPalette(tk.Frame):
    """Ctrl+K anywhere: a search box that opens any page or runs an action (scan drivers,
    check everything, switch theme...). Arrow keys pick, Enter runs, Esc closes."""

    def __init__(self, app):
        super().__init__(app, bd=0, highlightthickness=1)
        self.app, self.px = app, app.px
        px = self.px
        self.field = tk.Frame(self, bd=0, highlightthickness=0)
        self.field.pack(fill="x")
        self.glyph = tk.Canvas(self.field, width=px(40), height=px(48), highlightthickness=0, bd=0)
        self.glyph.pack(side="left")
        self.var = tk.StringVar()
        self.entry = tk.Entry(self.field, textvariable=self.var, bd=0, relief="flat", font=(FONT, 13))
        self.entry.pack(side="left", fill="x", expand=True, pady=px(12))
        self.hint = tk.Label(self.field, text="Esc to close", bd=0, font=(FONT, 9))
        self.hint.pack(side="right", padx=(px(8), px(16)))
        self.results = SearchResults(self, app, self._pick)
        self.results.pack(fill="x", padx=px(6), pady=(0, px(6)))
        self.var.trace_add("write", lambda *_a: self._changed())
        e = self.entry
        e.bind("<Down>", lambda _e: self.results.move(1) or "break")
        e.bind("<Up>", lambda _e: self.results.move(-1) or "break")
        e.bind("<Return>", lambda _e: self.results.pick() or "break")
        e.bind("<Escape>", lambda _e: self.close() or "break")
        e.bind("<FocusOut>", lambda _e: self.after(150, self._focus_check))
        self._back = None

    def is_open(self):
        return bool(self.winfo_manager())

    def toggle(self, _e=None):
        self.close() if self.is_open() else self.open()
        return "break"

    def open(self):
        app, px = self.app, self.px
        c = app.c
        try:
            self._back = app.focus_get()
        except (KeyError, tk.TclError):
            self._back = None
        self.configure(bg=c["surface"], highlightbackground=blend(c["surface"], c["accent"], 0.45),
                       highlightcolor=blend(c["surface"], c["accent"], 0.45))
        for w in (self.field, self.glyph):
            w.configure(bg=c["surface"])
        self.entry.configure(bg=c["surface"], fg=c["text"], insertbackground=c["text"])
        self.hint.configure(bg=c["surface"], fg=c["muted"])
        self.glyph.delete("all")
        draw_status_glyph(self.glyph, "search", px(24), px(24), c["muted"], lambda n: px(n) * 0.8)
        width = min(px(640), max(px(320), app.winfo_width() - px(120)))
        self.place(in_=app, relx=0.5, y=px(70), anchor="n", width=width)
        tk.Misc.lift(self)
        self.var.set("")
        self._changed()
        self.entry.focus_set()

    def close(self):
        if not self.is_open():
            return
        self.place_forget()
        try:
            if self._back is not None and self._back.winfo_exists():
                self._back.focus_set()
        except tk.TclError:
            pass

    def _focus_check(self):
        try:
            f = self.app.focus_get()
        except (KeyError, tk.TclError):
            f = None
        if f is None or not str(f).startswith(str(self)):
            self.close()

    def _changed(self):
        items = palette_items(self.app, self.var.get().strip())
        self.results.configure(height=self.results.height_for(len(items)))
        self.update_idletasks()
        self.results.show(items)

    def _pick(self, item):
        self.close()
        item["run"]()


class UserChip(tk.Canvas):
    """Who's signed in, like an account chip: a round avatar with initials, the name and the
    PC's name. compact=True shows the avatar only (a narrow window)."""

    def __init__(self, parent, app):
        super().__init__(parent, height=app.px(44), width=app.px(180), highlightthickness=0, bd=0)
        self.app, self.px = app, app.px
        self.name = windows_display_name()
        self.sub = os.environ.get("COMPUTERNAME", "") or "This PC"
        self.compact = False
        self.f_name = tkfont.Font(root=self, family=HEAD, size=10, weight="bold")
        self.f_sub = tkfont.Font(root=self, family=FONT, size=8)
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_compact(self, flag):
        if flag != self.compact:
            self.compact = flag
            self.redraw()

    @aa_drawn
    def redraw(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        px = self.px
        self.delete("all")
        self.configure(bg=c["surface"])
        r = px(20)
        tw = 0 if self.compact else max(self.f_name.measure(self.name), self.f_sub.measure(self.sub))
        want = int(2 * r + px(4) + (px(12) + tw if not self.compact else 0))
        if int(float(self.cget("width"))) != want:
            self.configure(width=want)
        cx, cy = r + px(2), px(22)
        for k in range(10):                                  # avatar: purple to orange, lit top-left
            f = 1 - k / 10
            o = r * 0.25 * (1 - f)
            self.create_oval(cx - r * f - o, cy - r * f - o, cx + r * f - o, cy + r * f - o,
                             fill=blend(c["accent"], c["orange"], k / 9 * 0.55), outline="")
        initials = "".join(p[0] for p in self.name.split()[:2]).upper() or "?"
        self.create_text(cx, cy, text=initials, fill="#ffffff", font=(HEAD, 11, "bold"))
        d = px(5)                                            # online dot
        self.create_oval(cx + r * 0.62 - d, cy - r * 0.78 - d, cx + r * 0.62 + d, cy - r * 0.78 + d,
                         fill=c["good"], outline=c["surface"], width=max(1, px(1.5)))
        if not self.compact:
            x = 2 * r + px(16)
            self.create_text(x, cy - px(8), text=self.name, anchor="w", fill=c["text"], font=self.f_name)
            self.create_text(x, cy + px(10), text=self.sub, anchor="w", fill=c["muted"], font=self.f_sub)


class DashboardTab(ttk.Frame):
    """Home page: a header card (greeting, page search, Check everything, notifications and
    who's signed in) over a grid of cards filled from saved scan results and live readings:
    updates and free space with their trends, updates per area and drive usage as bar
    charts, live CPU and memory as lines, and storage as rings."""

    def __init__(self, app, parent):
        px = app.px
        # top padding: the header card starts below the window's minimise/maximise/close buttons
        super().__init__(parent, style="App.TFrame", padding=(0, px(16), 0, 0))
        self.app, self.px = app, px
        self._job = None
        self._visible = False
        self._prev_cpu = None
        self._steps, self._step_i = [], -1
        self._panel = None                                  # open NotificationPanel, if any

        # ---- header card ----
        head = tk.Frame(self, highlightthickness=1, bd=0)
        head.pack(fill="x", pady=(0, px(16)))
        app._cards.append(head)
        hin = ttk.Frame(head, style="Card.TFrame", padding=(px(26), px(14), px(18), px(14)))
        hin.pack(fill="x")
        self._hin = hin
        # The controls are packed first so they keep their room; on a narrow page the
        # greeting's second line wraps instead (see _fit_header).
        right = ttk.Frame(hin, style="Card.TFrame")
        right.pack(side="right")
        self._head_right = right
        self.ring = HealthRing(hin, app, self._health_menu)
        self.ring.pack(side="left", padx=(0, px(16)))
        left = ttk.Frame(hin, style="Card.TFrame")
        left.pack(side="left", fill="x", expand=True)
        self.hello = ttk.Label(left, text=f"Hello {windows_display_name()}", style="DashHello.TLabel")
        self.hello.pack(anchor="w")
        self.last_lbl = ttk.Label(left, text="", style="CardMuted.TLabel", justify="left")
        self.last_lbl.pack(anchor="w", pady=(px(1), 0))
        links = ttk.Frame(left, style="Card.TFrame")
        links.pack(anchor="w", pady=(px(1), 0))
        self.sched_lbl = ttk.Label(links, text="", style="CardLink.TLabel", cursor="hand2")
        self.sched_lbl.pack(side="left")
        self.sched_lbl.bind("<Button-1>", self._schedule_menu)
        ttk.Label(links, text="·", style="CardMuted.TLabel").pack(side="left", padx=px(8))
        hist = ttk.Label(links, text="Activity history", style="CardLink.TLabel", cursor="hand2")
        hist.pack(side="left")
        hist.bind("<Button-1>", lambda _e: app.show_history())
        self.plan = app.settings.get("check_plan")         # shown at once; confirmed from the task below
        self.after(1500, self._read_plan)
        self.user = UserChip(right, app)
        self.user.pack(side="right")
        self.bell_btn = BellButton(right, app, self.toggle_notifications)
        self.bell_btn.pack(side="right", padx=(0, px(12)))
        self.btn_check = GradientButton(right, text="Check everything", style="Accent.TButton", command=self.check_all)
        self.btn_check.pack(side="right", padx=(0, px(14)))
        self.search_cv = tk.Canvas(right, width=px(250), height=px(42), highlightthickness=0, bd=0, cursor="xterm")
        self.search_cv.pack(side="right", padx=(0, px(14)))
        self.search_var = tk.StringVar()
        self.search_entry = tk.Entry(self.search_cv, textvariable=self.search_var, relief="flat", bd=0,
                                     highlightthickness=0, font=(FONT, 10))
        self.search_hint = tk.Label(self.search_cv, text="Search pages", bd=0, font=(FONT, 10), cursor="xterm")
        self._search_win = self.search_cv.create_window(px(42), px(21), window=self.search_entry, anchor="w",
                                                        width=px(196))
        self.search_cv.bind("<Configure>", lambda _e: self._draw_search())
        self.search_cv.bind("<Button-1>", lambda _e: self.search_entry.focus_set())
        self.search_hint.bind("<Button-1>", lambda _e: self.search_entry.focus_set())
        self.search_var.trace_add("write", lambda *_: self._search_changed())
        e = self.search_entry
        e.bind("<FocusIn>", lambda _e: (self._draw_search(), self._search_changed()))
        e.bind("<FocusOut>", lambda _e: (self._draw_search(), self.after(180, self._search_focus_lost)))
        e.bind("<Down>", lambda _e: self.results.move(1) or "break")
        e.bind("<Up>", lambda _e: self.results.move(-1) or "break")
        e.bind("<Return>", lambda _e: self.results.pick() or "break")
        e.bind("<Escape>", lambda _e: (self.search_var.set(""), self.focus_set()))
        self.results = SearchResults(self, app, self._open_result)
        hin.bind("<Configure>", lambda _e: self._fit_header(), add="+")

        # ---- cards ----
        grid = ttk.Frame(self, style="App.TFrame")
        grid.pack(fill="both", expand=True)
        for col in (0, 1, 2):
            grid.columnconfigure(col, weight=1, uniform="dash")
        grid.rowconfigure(0, weight=5)
        grid.rowconfigure(1, weight=6)
        g = px(8)
        stack = ttk.Frame(grid, style="App.TFrame")
        stack.grid(row=0, column=0, sticky="nsew", padx=(0, g), pady=(0, g))
        self.mini_upd = MiniStatCard(stack, app, "Updates available", "accent")
        self.mini_upd.pack(fill="both", expand=True, pady=(0, g))
        self.mini_free = MiniStatCard(stack, app, "Free disk space", "orange")
        self.mini_free.pack(fill="both", expand=True, pady=(g, 0))
        self.bar_upd = BarCard(grid, app, "Updates by area", "accent")
        self.bar_upd.grid(row=0, column=1, sticky="nsew", padx=(g, g), pady=(0, g))
        self.bar_drv = BarCard(grid, app, "Drive usage", "orange")
        self.bar_drv.grid(row=0, column=2, sticky="nsew", padx=(g, 0), pady=(0, g))
        self.line = LineCard(grid, app)
        self.line.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=(0, g), pady=(g, 0))
        self.line.on_click = lambda: self._open(app.monitor_tab)
        self.donut = DonutCard(grid, app)
        self.donut.grid(row=1, column=2, sticky="nsew", padx=(g, 0), pady=(g, 0))
        self.cards = (self.mini_upd, self.mini_free, self.bar_upd, self.bar_drv, self.line, self.donut, self.ring)

        self.bind("<Map>", lambda _e: self._on_visible(True), add="+")
        self.bind("<Unmap>", lambda _e: self._on_visible(False), add="+")

    # ---- header: search ------------------------------------------------------------
    def _search_focused(self):
        try:                       # focus_get() fails while focus is in a drop-down's popup list
            return self.focus_get() is self.search_entry
        except (KeyError, tk.TclError):
            return False

    def _draw_search(self):
        c = getattr(self.app, "c", None)
        if not c:
            return
        cv, px = self.search_cv, self.px
        w, h = cv.winfo_width(), cv.winfo_height()
        cv.delete("bg")
        cv.configure(bg=c["surface"])
        field = blend(c["surface"], c["text"], 0.05)
        focused = self._search_focused()
        round_rect(cv, 1, 1, w - 1, h - 1, (h - 2) / 2, fill=field,
                   outline=c["accent"] if focused else field, width=max(1, px(1.5)), tags=("bg",))
        draw_status_glyph(cv, "search", px(22), h / 2, c["muted"], lambda n: px(n) * 0.75)
        for item in cv.find_all():                           # the glyph belongs to the background
            if item != self._search_win and "bg" not in cv.gettags(item):
                cv.addtag_withtag("bg", item)
        cv.tag_lower("bg")
        cv.coords(self._search_win, px(40), h / 2)
        cv.itemconfigure(self._search_win, width=max(px(60), w - px(56)))
        self.search_entry.configure(bg=field, fg=c["text"], insertbackground=c["text"])
        self.search_hint.configure(bg=field, fg=c["muted"])
        if not self.search_var.get():
            self.search_hint.place(in_=self.search_entry, x=0, rely=0.5, anchor="w")
        else:
            self.search_hint.place_forget()

    def _search_items(self, q):
        """Pages (and Cleanup's two sections) matching every word of q."""
        app = self.app
        found = []
        for t in app.top_nb.tabs():
            label = app.top_nb.tab(t, "text")
            found.append(dict(label=label, sub="Page", icon=label, widget=app.nametowidget(t),
                              words=f"{label} {PAGE_KEYWORDS.get(label, '')}".lower()))
        found += [dict(label="Quick clean", sub="Cleanup · clear temp files and caches", icon="Cleanup",
                       widget=app.cleaner, words="quick clean temp cache cookies recycle bin cleaner"),
                  dict(label="Deep scan", sub="Cleanup · find clutter on your drives", icon="Junk",
                       widget=app.junk, words="deep scan junk duplicates installers leftovers large files")]
        words = q.lower().split()
        hits = [f for f in found if all(wd in f["words"] for wd in words)]
        hits.sort(key=lambda f: (not f["label"].lower().startswith(q.lower()), f["label"]))
        return hits[:6]

    def _search_changed(self):
        self._draw_search()
        q = self.search_var.get().strip()
        if not q or not self._search_focused():
            self.results.place_forget()
            return
        items = self._search_items(q)
        cv = self.search_cv
        x = cv.winfo_rootx() - self.winfo_rootx()
        y = cv.winfo_rooty() - self.winfo_rooty() + cv.winfo_height() + self.px(6)
        w = max(cv.winfo_width(), self.px(280))
        self.results.place(x=min(x, self.winfo_width() - w - self.px(4)), y=y, width=w,
                           height=self.results.height_for(len(items)))
        tk.Misc.lift(self.results)
        self.results.update_idletasks()
        self.results.show(items)

    def _search_focus_lost(self):
        if not self._search_focused():
            self.results.place_forget()

    def _open_result(self, item):
        self.search_var.set("")
        self.results.place_forget()
        self.focus_set()
        self.app.show_page(item["widget"])

    def _fit_header(self):
        """On a narrow page the account chip shows just its avatar, then the search narrows."""
        w, px = self._hin.winfo_width(), self.px
        if w < 40:
            return
        self.user.set_compact(w < px(1020))
        sw = px(250) if w >= px(900) else px(190)
        if int(float(self.search_cv.cget("width"))) != sw:
            self.search_cv.configure(width=sw)
        room = w - self._head_right.winfo_reqwidth() - self.ring.winfo_reqwidth() - px(56)
        self.last_lbl.configure(wraplength=max(px(140), room))

    # ---- saved results -------------------------------------------------------------
    def _res(self):
        return self.app.settings.get("dash", {}).get("res", {})

    def _open(self, page):
        self.app.show_page(page)

    def _rows(self):
        """Status of each check: (rows, things that need attention)."""
        app, res = self.app, self._res()

        def upd_row(title, keys, icon, page):
            got = [res[k] for k in keys if k in res]
            if not got:
                return dict(title=title, sub="Not checked yet", kind="muted", icon=icon, open=page, keys=keys)
            n = sum(r.get("updates", 0) for r in got)
            if any(r.get("err") for r in got) and not n:
                return dict(title=title, sub="Check failed - open to see why", kind="bad", icon=icon, open=page, keys=keys)
            if n:
                return dict(title=title, sub=f"{n} update{'s' if n != 1 else ''} available", kind="warn", icon=icon,
                            open=page, keys=keys)
            return dict(title=title, sub="Up to date", kind="good", icon=icon, open=page, keys=keys)

        pk = {t.label: t for t in app.pkg_tabs}
        runtime_tabs = [pk[k.split(":", 1)[1]] for k in DASH_RUNTIME_KEYS if k.split(":", 1)[1] in pk]

        def open_runtime():
            best = max(runtime_tabs, key=lambda t: res.get("pkg:" + t.label, {}).get("updates", 0), default=None)
            if best is not None:
                self._open(best)

        rows: "list[dict[str, typing.Any]]" = [
                upd_row("Drivers", ["drivers"], "driver", lambda: self._open(app.drivers_page)),
                upd_row("Programs", ["pkg:Programs"], "program",
                        lambda: self._open(pk["Programs"]) if "Programs" in pk else None),
                upd_row("Runtimes", list(DASH_RUNTIME_KEYS), "vc", open_runtime)]
        rows[2]["title"] = "Python, .NET & Visual C++"
        st = res.get("startup")
        if not st:
            rows.append(dict(title="Startup apps", sub="Not checked yet", kind="muted", icon="startup",
                             open=lambda: self._open(app.startup)))
        elif st.get("err"):
            rows.append(dict(title="Startup apps", sub="Check failed", kind="bad", icon="startup", open=lambda: self._open(app.startup)))
        elif st.get("unverified"):
            n = st["unverified"]
            rows.append(dict(title="Startup apps", sub=f"{n} app{'s' if n != 1 else ''} not verified", kind="warn",
                             icon="startup", open=lambda: self._open(app.startup)))
        else:
            rows.append(dict(title="Startup apps", sub=f"{st.get('enabled', 0)} of {st.get('apps', 0)} start with Windows",
                             kind="good", icon="startup", open=lambda: self._open(app.startup)))
        cl = res.get("cleaner")
        if not cl:
            rows.append(dict(title="Cleanup", sub="Not analyzed yet", kind="muted", icon="clean", open=lambda: self._open(app.cleaner)))
        else:
            b = cl.get("bytes", 0)
            rows.append(dict(title="Cleanup", sub=f"{fmt_bytes(b)} can be freed", kind="warn" if b >= 1 << 30 else "good",
                             icon="clean", open=lambda: self._open(app.cleaner)))
        rows[3].setdefault("keys", ["startup"])
        rows[4].setdefault("keys", ["cleaner"])
        attention = [r for r in rows if r["kind"] in ("warn", "bad")]
        return rows, attention

    def _notifications(self):
        """What the bell's panel lists: each check that needs attention, with details, plus
        drives that are almost full. The same things the bell's count adds up."""
        res = self._res()
        _rows, attention = self._rows()
        details = {
            "Drivers": "From Windows Update",
            "Programs": "Newer versions found by winget",
            "Startup apps": "No verified publisher - worth a look",
            "Cleanup": "Temporary files, caches and other clutter",
        }
        items = []
        for r in attention:
            keys = r.get("keys", [])
            when = max((res[k].get("at", 0) for k in keys if k in res), default=0)
            if r["kind"] == "bad":
                detail = "Open the page to see the error"
            elif r["title"].startswith("Python"):
                parts = [f"{k.split(':', 1)[1]} {res[k].get('updates', 0)}"
                         for k in keys if res.get(k, {}).get("updates")]
                detail = "  ·  ".join(parts)
            else:
                detail = details.get(r["title"], "")
            sub = r["sub"] + (f"  ·  {dash_ago(when)}" if when else "")
            items.append(dict(r, sub=sub, detail=detail))
        try:
            drives = list_drives()
        except Exception:
            drives = []
        for d in drives:
            if d["pct"] >= 90:
                items.append(dict(title=f"Drive {d['letter']} is almost full", sub=f"{d['pct']:.0f}% used",
                                  kind="bad" if d["pct"] >= 95 else "warn", icon="clean",
                                  detail=f"{fmt_bytes(d['free'], 1)} free of {fmt_bytes(d['total'], 1)}",
                                  open=lambda: self._open(self.app.cleaner)))
        return self._live_alerts() + items

    def _live_alerts(self):
        """Monitor alerts that are happening now (full drives are already listed above)."""
        w = getattr(self.app, "alerts", None)
        if w is None:
            return []
        return [dict(title=a["title"], sub=f"{a['sub']}  ·  since {dash_ago(a['at'])}", kind=a["kind"],
                     icon=a["icon"], detail=a["detail"], open=lambda: self._open(self.app.monitor_tab))
                for k, a in w.active.items() if not k.startswith("disk:")]

    def toggle_notifications(self):
        """Bell click: open the panel, or close it if it is already open."""
        if self._panel is not None:
            self._panel.close()
            return
        last = self._last_check()
        app = self.app
        self.bell_btn.ring()
        self._panel = NotificationPanel(
            app, self.bell_btn, self._notifications(),
            f"Last check: {dash_ago(last)}" if last else "Nothing checked yet",
            self.check_all, not (app.busy or self._step_i >= 0), self._panel_closed)

    def _panel_closed(self):
        self._panel = None

    def close_notifications(self):
        if self._panel is not None:
            self._panel.close()

    def _last_check(self):
        return max((r.get("at", 0) for r in self._res().values()), default=0)

    # ---- refresh -------------------------------------------------------------------
    def refresh(self):
        app = self.app
        if not hasattr(app, "cleaner"):
            return                                           # still building
        rows, attention = self._rows()
        try:
            drives = list_drives()
        except Exception:
            drives = []
        full = [d for d in drives if d["pct"] >= 90]
        n_att = len(attention) + (1 if full else 0) + len(self._live_alerts())
        last = self._last_check()
        self.bell_btn.set_count(n_att)
        self.ring.set(self.health(drives)[0])
        self._show_plan()
        app.set_nav_badge(self, str(n_att) if n_att else ("✓" if last else None),
                          "warn" if n_att else "good")

        # header line under the greeting
        if self._step_i >= 0:
            name = self._steps[self._step_i][0] if self._step_i < len(self._steps) else ""
            line = f"Checking your PC… {name} ({self._step_i + 1} of {len(self._steps)})"
        elif not last:
            line = "Press Check everything to look over your drivers, programs and more."
        elif n_att:
            line = (f"{n_att} thing{'s' if n_att != 1 else ''} need{'s' if n_att == 1 else ''} your attention"
                    f"  ·  last check {dash_ago(last)}")
        else:
            line = f"Everything checked is up to date  ·  last check {dash_ago(last)}"
        self.last_lbl.configure(text=line)
        self.btn_check.configure(state="disabled" if (app.busy or self._step_i >= 0) else "normal",
                                 text="Checking…" if self._step_i >= 0 else "Check everything")

        # updates: figure, trend and the change since the check before
        res = self._res()
        known = [k for k in DASH_UPDATE_KEYS if k in res]
        hist = [v for _t, v in app.settings.get("dash", {}).get("upd_hist", [])]
        open_upd = self.review if attention else (lambda: self._open(app.drivers_page))
        if known:
            total = sum(res[k].get("updates", 0) for k in known)
            if len(hist) >= 2:
                d = hist[-1] - hist[-2]
                delta, kind, up = ((str(d), "bad", True) if d > 0 else (str(-d), "good", False) if d < 0
                                   else ("No change", "muted", None))
                note = "Since the check before"
            else:
                delta, kind, up = "", "muted", None
                note = f"Across {len(known)} of {len(DASH_UPDATE_KEYS)} checks"
            self.mini_upd.set(str(total), note, delta, kind, up, hist or [total], open_upd)
        else:
            self.mini_upd.set("-", "Press Check everything", "", "muted", None, [], open_upd)

        # free space (one saved reading every 6 hours draws the trend)
        free = sum(d["free"] for d in drives)
        used = sum(d["used"] for d in drives)
        dash = app.settings.setdefault("dash", {})
        fh = dash.setdefault("free_hist", [])
        if drives and (not fh or time.time() - fh[-1][0] > 6 * 3600):
            fh.append([time.time(), free])
            del fh[:-20]
            save_settings(app.settings)
        open_clean = lambda: self._open(app.cleaner)
        if drives:
            series = [v for _t, v in fh[-11:]] + [free]
            if len(fh) >= 2:
                prev_t, prev = fh[-2] if time.time() - fh[-1][0] < 60 else fh[-1]
                d = free - prev
                if abs(d) >= 1 << 20:
                    delta, kind, up = fmt_bytes(abs(d)), ("good" if d > 0 else "bad" if d < -(1 << 30) else "muted"), d > 0
                else:
                    delta, kind, up = "No change", "muted", None
                note = f"Since {dash_ago(prev_t)}"
            else:
                pct = 100 - 100 * free / ((free + used) or 1)
                delta, kind, up = "", "muted", None
                note = f"{len(drives)} drive{'s' if len(drives) != 1 else ''}  ·  {pct:.0f}% used"
            self.mini_free.set(fmt_bytes(free, 1), note, delta, kind, up, series, open_clean)
        else:
            self.mini_free.set("-", "Couldn't read the drives", "", "muted", None, [], open_clean)

        # updates per area
        pk = {t.label: t for t in app.pkg_tabs}
        areas = [("Drivers", "drivers", app.drivers_page)] + [
            (short, "pkg:" + label, pk.get(label)) for short, label in
            (("Programs", "Programs"), ("Python", "Python"), (".NET", ".NET"), ("VC++", "VC++"))]
        bars, total, checked = [], 0, 0
        for short, key, page in areas:
            r = res.get(key)
            if r is None:
                val, tip = None, f"{short}: not checked yet"
            elif r.get("err") and not r.get("updates"):
                val, tip = None, f"{short}: the check failed"
            else:
                val = r.get("updates", 0)
                tip = f"{short}: {val} update{'s' if val != 1 else ''}"
            if r is not None:
                checked += 1
                total += r.get("updates", 0)
            bars.append(dict(label=short, value=val, tip=tip,
                             short={"Drivers": "Drv", "Programs": "Apps", "Python": "Py"}.get(short, short),
                             open=(lambda p=page: self._open(p)) if page is not None else None))
        top = nice_max(max([b["value"] or 0 for b in bars] + [1]))
        self.bar_upd.set(str(total) if checked else "-", "updates" if checked else "", f"{checked} of {len(areas)} checked",
                         bars, top, fmt=lambda v: f"{v:.0f}")

        # drive usage
        dbars = [dict(label=d["letter"], value=d["pct"],
                      tip=f"{d['letter']} {d['pct']:.0f}% used · {fmt_bytes(d['free'], 1)} free",
                      open=open_clean) for d in drives]
        pct_all = 100.0 * used / ((used + free) or 1)
        self.bar_drv.set(f"{pct_all:.0f}%" if drives else "-", "used" if drives else "",
                         f"{len(drives)} drive{'s' if len(drives) != 1 else ''}", dbars, 100,
                         fmt=lambda v: f"{v:.0f}%")
        self.donut.set(used, free, len(drives), open_clean)

    # ---- health score ----------------------------------------------------------------
    def health(self, drives=None):
        if drives is None:
            try:
                drives = list_drives()
            except Exception:
                drives = []
        return health_score(self._res(), drives, len(self._live_alerts()))

    def _health_menu(self, e):
        app, c = self.app, self.app.c
        score, lost = self.health()
        m = tk.Menu(self, tearoff=0, bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                    activeforeground=c["accent_text"], disabledforeground=c["muted"], bd=0, font=(FONT, 10))
        if score is None:
            m.add_command(label="Press Check everything to get a health score", command=self.check_all)
        else:
            m.add_command(label=f"PC health {score} / 100  ·  {health_word(score)}", state="disabled")
            hist = [v for _t, v in app.settings.get("dash", {}).get("health_hist", [])]
            if len(hist) >= 2 and hist[-1] != hist[-2]:
                d = hist[-1] - hist[-2]
                m.add_command(label=f"{'Up' if d > 0 else 'Down'} {abs(d)} since the check before", state="disabled")
            m.add_separator()
            pages = {"drivers": app.drivers_page, "startup": app.startup, "cleaner": app.cleaner,
                     "monitor": app.monitor_tab, "dashboard": None,
                     "programs": next((t for t in app.pkg_tabs if t.label == "Programs"), None),
                     "runtimes": next((t for t in app.pkg_tabs if t.label != "Programs"), None)}
            if not lost:
                m.add_command(label="Nothing is lowering it - well done", state="disabled")
            for pts, why, key in lost:
                page = pages.get(key)
                m.add_command(label=f"−{pts}   {why}",
                              command=(lambda p=page: self._open(p)) if page is not None else self.check_all)
        m.tk_popup(e.x_root, e.y_root)

    # ---- scheduled check -------------------------------------------------------------
    def _read_plan(self):
        def work():
            plan = check_schedule()
            self.app.ui(lambda: self._plan_ready(plan))
        threading.Thread(target=work, daemon=True).start()

    def _plan_ready(self, plan):
        if plan != self.app.settings.get("check_plan"):
            if plan:
                self.app.settings["check_plan"] = plan
            else:
                self.app.settings.pop("check_plan", None)
            save_settings(self.app.settings)
        self.plan = plan
        self._show_plan()

    def _show_plan(self):
        self.sched_lbl.configure(text=f"Automatic check: {CHECK_PLANS[self.plan][1]}  ▾" if self.plan
                                 else "Automatic check: off  ▾")

    def _schedule_menu(self, _e=None):
        c = self.app.c
        m = tk.Menu(self, tearoff=0, bg=c["surface2"], fg=c["text"], activebackground=c["accent"],
                    activeforeground=c["accent_text"], disabledforeground=c["muted"], bd=0, font=(FONT, 10))
        m.add_command(label="Run Check everything on its own and tell me what it finds:", state="disabled")
        for key, (label, _short, _args) in CHECK_PLANS.items():
            m.add_command(label=("✓  " if key == self.plan else "     ") + label, command=lambda k=key: self._set_plan(k))
        m.add_separator()
        m.add_command(label=("✓  " if not self.plan else "     ") + "Off", command=lambda: self._set_plan(None))
        b = self.sched_lbl
        m.tk_popup(b.winfo_rootx(), b.winfo_rooty() + b.winfo_height())

    def _set_plan(self, plan):
        if plan == self.plan:
            return
        self.sched_lbl.configure(text="Automatic check: saving…")

        def work():
            ok, msg = set_check_schedule(plan)
            self.app.ui(lambda: self._plan_set(plan, ok, msg))
        threading.Thread(target=work, daemon=True).start()

    def _plan_set(self, plan, ok, msg):
        app = self.app
        if ok:
            old = self.plan
            self._plan_ready(plan)
            add_history("Automatic check: " + (CHECK_PLANS[plan][0].lower() if plan else "turned off"), "Dashboard",
                        "other", {"type": "plan", "prev": old})
            app.log(f"Automatic check: {CHECK_PLANS[plan][0].lower()}." if plan else "Automatic check turned off.")
            app.status.set(f"Check everything will run {CHECK_PLANS[plan][0].lower()}, even when the app is closed."
                           if plan else "Automatic check turned off.")
        else:
            self._show_plan()
            messagebox.showerror("Automatic check", f"Windows Task Scheduler didn't accept it:\n\n{msg}", parent=app)

    def scheduled_finished(self):
        """End of a check started by the scheduled task: say what it found in a Windows
        notification; close again if nobody opened the window meanwhile."""
        app = self.app
        score, _lost = self.health()
        _rows, attention = self._rows()
        n = len(attention)
        text = (f"{n} thing{'s' if n != 1 else ''} need{'s' if n == 1 else ''} your attention. " if n
                else "Everything checked is up to date. ")
        if score is not None:
            text += f"PC health {score}/100 ({health_word(score)})."
        windows_popup("PRO Driver Updater: check finished", text, "Warning" if n else "Info")
        app.log("Automatic check finished: " + text)
        if app.state() in ("iconic", "withdrawn"):
            # nothing to see: close soon. Something found: wait in the tray a while, so clicking
            # the notification or the icon opens it
            app.after(600000 if n else 15000,
                      lambda: app.close_app() if app.state() in ("iconic", "withdrawn") else None)

    # ---- actions -------------------------------------------------------------------
    def review(self):
        rows, attention = self._rows()
        if attention:
            attention[0]["open"]()
        else:
            self._open(self.app.cleaner) if any(d["pct"] >= 90 for d in list_drives()) else None

    def check_all(self):
        app = self.app
        if app.busy or self._step_i >= 0:
            return
        steps = [("Drivers", app.start_scan)]
        steps += [(t.label, t.start_check) for t in app.pkg_tabs]
        steps.append(("Startup apps", app.startup.start_scan))
        if app.cleaner.selected_ids():
            steps.append(("Cleanup analysis", app.cleaner.start_analyze))
        self._steps, self._step_i = steps, -1
        app._force_owner = "Dashboard"                     # progress + status show on this page
        app.log("Check everything: " + ", ".join(n for n, _f in steps) + ".")
        self._next()

    def _next(self):
        app = self.app
        if app.busy:
            self.after(400, self._next)
            return
        self._step_i += 1
        if self._step_i >= len(self._steps):
            self._steps, self._step_i = [], -1
            app._force_owner = None
            app._dash_hist_push()
            score, _lost = self.health()
            if score is not None:
                hh = app.settings.setdefault("dash", {}).setdefault("health_hist", [])
                hh.append([time.time(), score])
                del hh[:-20]
            save_settings(app.settings)
            app.status.set("Check everything finished.")
            self.refresh()
            if getattr(app, "scheduled_run", False):
                app.scheduled_run = False
                self.scheduled_finished()
            return
        self.refresh()
        name, fn = self._steps[self._step_i]
        try:
            fn()
        except Exception as exc:
            app.log(f"ERROR: {name} could not start: {exc}")
        self.after(400, self._next)

    # ---- live chart ----------------------------------------------------------------
    def _on_visible(self, shown):
        if shown and not self._visible:
            self._visible = True
            self.refresh()
            self._prev_cpu = None
            self._tick()
        elif not shown and self._visible:
            self._visible = False
            self.close_notifications()
            self.results.place_forget()
            if self._job:
                self.after_cancel(self._job)
                self._job = None

    def _tick(self):
        self._job = None
        if not self._visible:
            return
        try:
            cur = cpu_times()
            if self._prev_cpu is not None:
                self.line.push(usage_from(self._prev_cpu, cur), memory_status()["pct"])
            self._prev_cpu = cur
        except Exception:
            pass
        self._job = self.after(1000, self._tick)

    def apply_colors(self, c):
        self.close_notifications()
        self.results.place_forget()
        for card in self.cards:
            card.redraw()
        self.bell_btn.redraw()
        self.user.redraw()
        self._draw_search()


# --------------------------------------------------------------------------
# Welcome: the landing page. Three big cards (Cleanup, Optimization, Updates).
# Hovering lifts a card; clicking selects it: it pops forward in purple, the other
# cards and the sidebar grey out, and a round button pops up on it that opens the page.
# --------------------------------------------------------------------------

def _png_chunks(raw):
    pos = 8
    while pos + 8 <= len(raw):
        n, typ = struct.unpack(">I4s", raw[pos:pos + 8])
        yield typ, raw[pos + 8:pos + 8 + n]
        pos += 12 + n


def png_rgba_decode(raw):
    """(width, height, RGBA bytes) of an 8-bit RGBA, non-interlaced PNG; None for other kinds."""
    ihdr, idat = None, []
    for typ, data in _png_chunks(raw):
        if typ == b"IHDR":
            ihdr = struct.unpack(">IIBBBBB", data[:13])
        elif typ == b"IDAT":
            idat.append(data)
    if not ihdr or ihdr[2:5] != (8, 6, 0) or ihdr[6] != 0:
        return None
    w, h = ihdr[0], ihdr[1]
    data = zlib.decompress(b"".join(idat))
    stride, bpp = w * 4, 4
    out = bytearray(h * stride)
    prev = bytearray(stride)
    pos = 0
    for y in range(h):
        ft = data[pos]
        row = bytearray(data[pos + 1:pos + 1 + stride])
        pos += 1 + stride
        if ft == 1:
            for i in range(bpp, stride):
                row[i] = (row[i] + row[i - bpp]) & 255
        elif ft == 2:
            for i in range(stride):
                row[i] = (row[i] + prev[i]) & 255
        elif ft == 3:
            for i in range(stride):
                row[i] = (row[i] + (((row[i - bpp] if i >= bpp else 0) + prev[i]) >> 1)) & 255
        elif ft == 4:
            for i in range(stride):
                a = row[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                row[i] = (row[i] + (a if pa <= pb and pa <= pc else (b if pb <= pc else c))) & 255
        out[y * stride:(y + 1) * stride] = row
        prev = row
    return w, h, out


def png_rgba_encode(w, h, pixels):
    """An RGBA PNG (no row filters) from raw pixels."""
    stride = w * 4
    raw = b"".join(b"\x00" + bytes(pixels[y * stride:(y + 1) * stride]) for y in range(h))

    def chunk(typ, data):
        return struct.pack(">I", len(data)) + typ + data + struct.pack(">I", zlib.crc32(typ + data) & 0xffffffff)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))


def greyed_rgba(pixels, amount):
    """Pixels drained of colour and partly faded (amount 0..1), for the dimmed sidebar logo."""
    out = bytearray(pixels)
    k, fade = 0.85 * amount, 1.0 - 0.45 * amount
    for i in range(0, len(out), 4):
        r, g, b = out[i], out[i + 1], out[i + 2]
        lum = 0.3 * r + 0.59 * g + 0.11 * b
        out[i] = int(r + (lum - r) * k)
        out[i + 1] = int(g + (lum - g) * k)
        out[i + 2] = int(b + (lum - b) * k)
        out[i + 3] = int(out[i + 3] * fade)
    return out


class Spring:
    """A value that follows its target like a damped spring: it can change direction
    mid-way without a jump, and with z below 1 it overshoots a little (a 'pop')."""
    __slots__ = ("x", "v", "target", "k", "z")

    def __init__(self, x=0.0, k=180.0, z=0.8):
        self.x, self.v, self.target, self.k, self.z = float(x), 0.0, float(x), k, z

    def snap(self, value):
        self.x = self.target = float(value)
        self.v = 0.0

    def step(self, dt):
        """Advance dt seconds; returns True while it is still moving."""
        if self.x == self.target and self.v == 0.0:
            return False
        n = max(1, int(dt * 240) + 1)
        h, w = dt / n, math.sqrt(self.k)
        for _ in range(n):
            self.v += (self.k * (self.target - self.x) - 2 * self.z * w * self.v) * h
            self.x += self.v * h
        if abs(self.target - self.x) < 0.0015 and abs(self.v) < 0.01:
            self.x, self.v = self.target, 0.0
        return True


WELCOME_CARDS = (
    {"title": "Cleanup", "page": "Cleanup", "icon": "trash", "go": "OPEN CLEANUP",
     "fill": ("#c9dcff", "#ffffff"), "ink": "#2c63f2",
     "text": "With one click, clear temp files, browser caches and other junk to free up space on your drives."},
    {"title": "Optimization", "page": "Startup Apps", "icon": "rocket", "go": "OPEN STARTUP APPS",
     "fill": ("#15122c", "#3d3680"), "ink": "#15122c",
     "text": "Start Windows faster: see which apps launch when you sign in and keep only the ones you need."},
    {"title": "Updates", "page": "Programs", "icon": "sync", "go": "OPEN APP UPDATES",
     "fill": ("#e4dafe", "#ffffff"), "ink": "#7c3aed",
     "text": "Keep your apps up to date: find newer versions of your programs and update them in one go."},
)


class WelcomePage(tk.Canvas):
    """The landing page, drawn on one canvas.
      enter:  the heading and the three cards rise and fade in, one after another
      hover:  the card lifts towards you (spring), its shadow deepens, its icon comes alive
              (the bin's lid opens, the rocket's flame roars, the update arrows turn)
      select: (click, or the arrow keys) the card pops forward in purple, the others shrink
              and grey out, and so does the sidebar; a round orange button bounces up on the
              card's bottom edge with ripples running out of it
      go:     that button (or Enter, or a double-click) opens the card's page.
    Esc, or a click beside the cards, goes back. Everything follows springs, so any change
    of mind mid-animation flows on smoothly; with Windows animations off it just switches."""

    SEL_COLS = {"dark": ("#8b5cf6", "#4c1d95"), "light": ("#8b5cf6", "#6427d3")}
    HEAD_COLS = ("#6a2ee0", "#c84fe6")
    SHADOW = {"dark": "#000000", "light": "#4c2d91"}
    GO_COLS = ("#ff6f5e", "#ffa45f")
    ENTER_S = 1.0

    def __init__(self, app, parent):
        super().__init__(parent, highlightthickness=0, bd=0, takefocus=1)
        self.app, self.px = app, app.px
        n = len(WELCOME_CARDS)
        self.hov = [Spring(k=240, z=0.72) for _ in range(n)]      # pointer over the card
        self.sel = [Spring(k=200, z=0.56) for _ in range(n)]      # the chosen card (pops)
        self.btn_hov = [Spring(k=320, z=0.9) for _ in range(n)]   # pointer over its Start button
        self.spin = [0.0] * n                                     # the update arrows' angle
        self.dim = Spring(k=150, z=1.0)                            # the rest greyed out
        self.go = Spring(k=300, z=0.42)                            # the round button (bouncy)
        self.go_hov = Spring(k=320, z=0.7)
        self.hover = self.selected = self.btn_hover = self.arrow_hover = None
        self.go_hover, self.go_card, self.go_at = False, None, 0.0
        self.pressing = self._going = False
        self.shown, self.enter_t0 = False, None
        self._t0 = self._last = time.perf_counter()
        self.t = 0.0
        self._job = None
        self._anim, self._anim_at = True, -10.0
        self._geo, self._btns, self._arrows, self._go_geo, self._order = {}, {}, [], None, list(range(n))
        self._fonts, self._sizes, self._fit = {}, {}, {}
        # Anti-aliased art: per card, a picture of the card and a small one of its round badge
        # (whose icon moves on its own), plus one of the round button. Painters record each frame.
        self._art = [AAImage(self) for _ in range(n)]
        self._badge = [AAImage(self) for _ in range(n)]
        self._go_img = AAImage(self)
        self._p = [AAPainter() for _ in range(n)]
        self._pb = [AAPainter() for _ in range(n)]
        self._pg = AAPainter()
        self._badge_box, self._go_box = {}, None
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<Double-Button-1>", self._on_double)
        self.bind("<Left>", lambda _e: self._step(-1))
        self.bind("<Right>", lambda _e: self._step(1))
        self.bind("<Return>", lambda _e: self._enter())
        self.bind("<KP_Enter>", lambda _e: self._enter())
        self.bind("<space>", lambda _e: self._enter())
        self.bind("<Escape>", lambda _e: self.deselect())

    # ---- the page being opened / left ------------------------------------------------------
    def on_show(self):
        """Opened: start fresh (nothing chosen) and play the entrance."""
        self.shown = True
        for s in self.hov + self.sel + self.btn_hov:
            s.snap(0.0)
        self.go.snap(0.0)
        self.go_hov.snap(0.0)
        self.selected = self.hover = self.btn_hover = self.arrow_hover = None
        self.go_hover, self.go_card = False, None
        self.pressing = self._going = False
        self.enter_t0 = None                  # set by the first frame that is really on screen
        self.kick()
        self.after(80, self._take_focus)

    def on_hide(self):
        """Left: drop the choice; the sidebar fades back to purple while the next page slides in."""
        self.shown = False
        self.selected = self.hover = self.btn_hover = self.arrow_hover = None
        self.go_hover = self.pressing = False
        self.kick()

    def _take_focus(self):
        try:
            if self.shown and self.winfo_viewable():
                self.focus_set()
        except tk.TclError:
            pass

    # ---- choosing --------------------------------------------------------------------------
    def select(self, i):
        i %= len(WELCOME_CARDS)
        if self.selected == i:
            return
        if self.selected is not None or self.go_card != i:
            self.go.snap(0.0)                 # the button pops up again on the new card
        self.selected, self.go_card = i, i
        self.go_at = time.perf_counter() + 0.16   # just after the card has popped
        self.pressing = False
        self.kick()

    def deselect(self):
        if self.selected is None:
            return
        self.selected = None
        self.go_hover = self.pressing = False
        self.kick()

    def _page_widget(self, title):
        nb = self.app.top_nb
        for t in nb.tabs():
            if nb.tab(t, "text") == title:
                return self.app.nametowidget(t)
        return None

    def open(self, i):
        """Press the round button: it dips, then the card's page opens."""
        if self._going:
            return
        page = self._page_widget(WELCOME_CARDS[i]["page"])
        if page is None:
            return
        self._going = self.pressing = True
        self.kick()

        def go():
            self._going = self.pressing = False
            if self.shown:
                self.app.show_page(page)
        self.after(150, go)

    def _step(self, d):
        n = len(WELCOME_CARDS)
        if self.selected is None:
            self.select(0 if d > 0 else n - 1)
        else:
            self.select(self.selected + d)

    def _enter(self):
        if self.selected is None:
            self.select(0)
        else:
            self.open(self.selected)

    # ---- pointer -----------------------------------------------------------------------------
    def _hit(self, x, y):
        """('go' | 'arrow' | 'btn' | 'card', index or step) under the pointer, or (None, None)."""
        g = self._go_geo
        if g and (x - g[0]) ** 2 + (y - g[1]) ** 2 <= g[2] ** 2:
            return "go", g[3]
        for x0, y0, x1, y1, d in self._arrows:
            if x0 <= x <= x1 and y0 <= y <= y1:
                return "arrow", d
        for i in reversed(self._order):       # the topmost card first
            r = self._geo.get(i)
            if r and r[0] <= x <= r[2] and r[1] <= y <= r[3]:
                b = self._btns.get(i)
                if b and b[0] <= x <= b[2] and b[1] <= y <= b[3]:
                    return "btn", i
                return "card", i
        return None, None

    def _on_motion(self, e):
        kind, i = self._hit(e.x, e.y)
        state = (i if kind in ("card", "btn") else None, i if kind == "btn" else None,
                 kind == "go", i if kind == "arrow" else None)
        if state != (self.hover, self.btn_hover, self.go_hover, self.arrow_hover):
            self.hover, self.btn_hover, self.go_hover, self.arrow_hover = state
            hand = kind in ("go", "arrow", "btn") or (kind == "card" and i != self.selected)
            self.configure(cursor="hand2" if hand else "")
            self.kick()

    def _on_leave(self, _e):
        if (self.hover, self.btn_hover, self.go_hover, self.arrow_hover) != (None, None, False, None):
            self.hover = self.btn_hover = self.arrow_hover = None
            self.go_hover = False
            self.configure(cursor="")
            self.kick()

    def _on_click(self, e):
        self.focus_set()
        kind, i = self._hit(e.x, e.y)
        if kind == "go":
            self.open(i)
        elif kind == "arrow":
            if self.selected is not None:
                self.select(self.selected + i)
        elif kind in ("card", "btn"):
            if i != self.selected:
                self.select(i)
        else:
            self.deselect()
        self._on_motion(e)

    def _on_double(self, e):
        kind, i = self._hit(e.x, e.y)
        if kind in ("card", "btn"):
            self.select(i)
            self.open(i)

    # ---- animation clock -----------------------------------------------------------------------
    def kick(self):
        if self._job is None:
            self._last = time.perf_counter()
            self._job = self.after(1, self._tick)

    def _tick(self):
        self._job = None
        now = time.perf_counter()
        dt, self._last = min(0.05, max(0.0, now - self._last)), now
        self.t = now - self._t0
        if now - self._anim_at > 1.0:
            self._anim, self._anim_at = windows_animations_on(), now
        anim = self._anim
        try:
            vis = bool(self.winfo_viewable()) and self.winfo_width() > 50
        except tk.TclError:
            return
        if self.shown and vis and self.enter_t0 is None:
            self.enter_t0 = now
        sel, n = self.selected, len(WELCOME_CARDS)
        for i in range(n):
            self.hov[i].target = 1.0 if (self.hover == i and sel != i) else 0.0
            self.sel[i].target = 1.0 if sel == i else 0.0
            self.btn_hov[i].target = 1.0 if self.btn_hover == i else 0.0
        self.dim.target = 1.0 if sel is not None else 0.0
        self.go.target = ((0.84 if self.pressing else 1.0) if (sel is not None and now >= self.go_at) else 0.0)
        self.go_hov.target = 1.0 if self.go_hover else 0.0
        moving = False
        for s in self.hov + self.sel + self.btn_hov + [self.dim, self.go, self.go_hov]:
            if anim:
                moving = s.step(dt) or moving
            else:
                s.snap(s.target)
        if sel is None and self.go.x == 0.0:
            self.go_card = None
        for i in range(n):
            self.spin[i] = (self.spin[i] + dt * 160 * max(0.0, min(1.0, max(self.hov[i].x, self.sel[i].x)))) % 360
        self.app.set_side_dim(max(0.0, min(1.0, self.dim.x)))
        if vis:
            self._draw()
        entering = self.enter_t0 is not None and now - self.enter_t0 < self.ENTER_S
        alive = vis and anim and (sel is not None or any(h.x > 0.005 for h in self.hov))
        waiting = self.shown and self.enter_t0 is None            # not on screen yet
        fading = self.dim.x != self.dim.target or self.dim.v != 0.0      # the sidebar is still changing
        if moving or alive or (entering and anim) or waiting:
            # About one frame every 22 ms, counted from this frame's start, so a frame that
            # took long to paint isn't followed by the full wait as well.
            spent = int((time.perf_counter() - now) * 1000)
            self._job = self.after(max(1, 22 - spent) if (vis or fading) else 100, self._tick)

    # ---- drawing helpers ---------------------------------------------------------------------
    def _font(self, key, size, bold=False):
        f = self._fonts.get(key)
        if f is None:
            f = self._fonts[key] = tkfont.Font(root=self, family=HEAD if bold else FONT, size=-12,
                                               weight="bold" if bold else "normal")
        s = -max(7, int(round(size)))
        if self._sizes.get(key) != s:
            f.configure(size=s)
            self._sizes[key] = s
        return f

    @staticmethod
    def _star(p, x, y, r, fill):
        pts = []
        for k in range(8):
            a = math.radians(45 * k - 90)
            rr = r * (1.0 if k % 2 == 0 else 0.32)
            pts += [x + rr * math.cos(a), y + rr * math.sin(a)]
        p.poly(pts, fill=fill)

    # ---- the icons in the cards' circles ------------------------------------------------------
    # How big each icon's picture square is, in badge radii (the pictures fill their squares).
    ART_SCALE = {"trash": 1.3, "rocket": 1.6, "sync": 1.36}
    ART_LIFT = {"rocket": 0.08}         # raised by this share of its square: room for the flame to grow
    _art_ok = None

    @classmethod
    def _art_ready(cls):
        """True once every part of the KIE pictures (ART_TABLES: the Welcome cards, the
        Uninstaller, the four updater logos) has loaded; else the drawn versions are used."""
        if cls._art_ok is None:
            try:
                gp = _Gdip.api()
                cls._art_ok = all(AAPainter.sprite_bitmap(gp, (icon, part)) is not None
                                  for table in ART_TABLES
                                  for icon, parts in table.items() for part in parts)
            except Exception:
                cls._art_ok = False
        return cls._art_ok

    def _icon_art(self, p, kind, cx, cy, R, i, col, e, tint):
        """The card's icon from its KIE pictures, moving the same way as the drawn one."""
        t = self.t
        grey, fade, bg = tint
        S = R * self.ART_SCALE[kind]
        x0, y0 = cx - S / 2, cy - S / 2 - S * self.ART_LIFT.get(kind, 0.0)

        def part(name, dx=0.0, dy=0.0, **kw):
            p.sprite((kind, name), x0 + dx, y0 + dy, S, pivot=WELCOME_ART[kind][name]["pivot"],
                     grey=grey, fade=fade, bg=bg, **kw)
        if kind == "trash":                    # the lid swings open on its hinge, sparkles appear
            part("bin")
            part("lid", angle=32 * e)
            if e > 0.05:                       # gold: white would vanish on the light badge
                gold = col("#fbbf24")
                tw = 0.8 + 0.2 * math.sin(t * 7 + i)
                self._star(p, cx + R * 0.56, cy - R * 0.52, R * 0.13 * e * tw, gold)
                self._star(p, cx + R * 0.68, cy - R * 0.18, R * 0.075 * e * (1.8 - tw), gold)
        elif kind == "rocket":                 # it lifts a little, its flame grows and flickers
            for k, (sx, sy) in enumerate(((-0.5, -0.36), (0.46, -0.46), (0.52, 0.28), (-0.44, 0.42),
                                          (-0.12, -0.7), (0.2, 0.62))):
                glow = 0.45 + 0.4 * math.sin(t * 3 + k * 1.7)
                rr = R * 0.03
                p.oval(cx + sx * R - rr, cy + sy * R - rr, cx + sx * R + rr, cy + sy * R + rr,
                       fill=col(blend("#15122c", "#ffffff", glow)))
            up = R * (0.07 * e + 0.025 * e * math.sin(t * 9))
            grow = 1 + e * (0.38 + 0.14 * math.sin(t * 31 + i))        # as the drawn flame's length
            part("flame", dy=-up, sx=1 + 0.06 * e * math.sin(t * 23 + i), sy=grow)
            part("rocket", dy=-up)
        else:                                  # updates: the ring of arrows turns, the arrow bobs
            part("ring", angle=-self.spin[i])                  # clockwise, the way its arrows point
            part("arrow", dy=R * 0.05 * math.sin(t * 7) * e)

    def _icon(self, p, kind, cx, cy, R, i, col, e, tint=(0.0, 1.0, None)):
        """Paint one card's icon with painter p. e (0..1): how alive it is (hovered or chosen).
        tint: (grey, fade, page colour), for the pictures, which col() can't reach."""
        if kind in WELCOME_ART and self._art_ready():
            self._icon_art(p, kind, cx, cy, R, i, col, e, tint)
            return
        t = self.t
        if kind == "trash":                    # recycle bin: its lid swings open, sparkles appear
            white, slat = col("#ffffff"), col("#2c63f2")
            lw = max(2.0, R * 0.085)
            ang = math.radians(32 * e)
            hx, hy = cx - R * 0.42, cy - R * 0.25

            def rot(x, y):
                dx, dy = x - hx, y - hy
                return (hx + dx * math.cos(ang) + dy * math.sin(ang),
                        hy - dx * math.sin(ang) + dy * math.cos(ang))
            p.poly((cx - R * 0.33, cy - R * 0.13, cx + R * 0.33, cy - R * 0.13,
                    cx + R * 0.26, cy + R * 0.48, cx - R * 0.26, cy + R * 0.48),
                   fill=white, outline=white, width=max(1.0, lw * 0.6))
            for k in (-0.13, 0.0, 0.13):
                p.line((cx + k * R, cy - R * 0.01, cx + k * R * 0.88, cy + R * 0.36), slat, max(1.0, R * 0.06))
            hp = [*rot(cx - R * 0.11, hy), *rot(cx - R * 0.11, hy - R * 0.13),
                  *rot(cx + R * 0.11, hy - R * 0.13), *rot(cx + R * 0.11, hy)]
            p.line(hp, white, max(1.0, lw * 0.7), round_ends=False)
            p.line((*rot(cx - R * 0.42, hy), *rot(cx + R * 0.42, hy)), white, lw)
            if e > 0.05:
                tw = 0.8 + 0.2 * math.sin(t * 7 + i)
                self._star(p, cx + R * 0.5, cy - R * 0.5, R * 0.13 * e * tw, white)
                self._star(p, cx + R * 0.62, cy - R * 0.16, R * 0.075 * e * (1.8 - tw), white)
        elif kind == "rocket":                 # rocket: lifts a little, its flame grows and flickers
            for k, (sx, sy) in enumerate(((-0.5, -0.36), (0.46, -0.46), (0.52, 0.28), (-0.44, 0.42),
                                          (-0.12, -0.7), (0.2, 0.62))):
                glow = 0.45 + 0.4 * math.sin(t * 3 + k * 1.7)
                rr = R * 0.03
                p.oval(cx + sx * R - rr, cy + sy * R - rr, cx + sx * R + rr, cy + sy * R + rr,
                       fill=col(blend("#15122c", "#ffffff", glow)))
            up = R * (0.07 * e + 0.025 * e * math.sin(t * 9))
            y = cy - up
            fb = y + R * 0.26
            flen = R * (0.2 + 0.17 * e + 0.06 * e * math.sin(t * 31 + i))
            p.poly((cx - R * 0.13, fb - R * 0.03, cx + R * 0.13, fb - R * 0.03,
                    cx + R * 0.08, fb + flen * 0.55, cx, fb + flen, cx - R * 0.08, fb + flen * 0.55),
                   fill=col("#fb923c"), smooth=True)
            p.poly((cx - R * 0.07, fb - R * 0.02, cx + R * 0.07, fb - R * 0.02,
                    cx + R * 0.045, fb + flen * 0.38, cx, fb + flen * 0.62, cx - R * 0.045, fb + flen * 0.38),
                   fill=col("#fde68a"), smooth=True)
            fin = col("#f43f5e")
            for s in (-1, 1):
                p.poly((cx + s * R * 0.18, y - R * 0.02, cx + s * R * 0.38, y + R * 0.26,
                        cx + s * R * 0.34, y + R * 0.33, cx + s * R * 0.18, y + R * 0.24), fill=fin)
            p.poly((cx - R * 0.11, y + R * 0.22, cx + R * 0.11, y + R * 0.22,
                    cx + R * 0.11, y + R * 0.31, cx - R * 0.11, y + R * 0.31), fill=col("#a5b4fc"))
            p.poly((cx, y - R * 0.62, cx + R * 0.14, y - R * 0.46, cx + R * 0.21, y - R * 0.2,
                    cx + R * 0.2, y + R * 0.27, cx - R * 0.2, y + R * 0.27, cx - R * 0.21, y - R * 0.2,
                    cx - R * 0.14, y - R * 0.46), fill=col("#f5f3ff"), smooth=True)
            wr = R * 0.1
            p.oval(cx - wr, y - R * 0.16 - wr, cx + wr, y - R * 0.16 + wr, fill=col("#60a5fa"),
                   outline=col("#312e81"), width=max(1.0, R * 0.04))
        else:                                  # updates: two arrows turning round a download arrow
            pc = col("#7c3aed")
            rr, lw = R * 0.46, max(2.0, R * 0.1)
            for base in (30, 210):
                st, ex = base + self.spin[i], 125
                p.arc(cx - rr, cy - rr, cx + rr, cy + rr, st, ex, pc, lw)
                a = math.radians(st + ex)
                ax, ay = cx + rr * math.cos(a), cy - rr * math.sin(a)
                dx, dy = -math.sin(a), -math.cos(a)            # the way the arrow travels
                nx, ny = math.cos(a), -math.sin(a)
                hl, hw, bk = R * 0.2, R * 0.15, R * 0.03
                p.poly((ax + dx * hl, ay + dy * hl,
                        ax + nx * hw - dx * bk, ay + ny * hw - dy * bk,
                        ax - nx * hw - dx * bk, ay - ny * hw - dy * bk), fill=pc, outline=pc, width=1.0)
            b = R * 0.05 * math.sin(t * 7) * e
            p.line((cx, cy - R * 0.2 + b, cx, cy + R * 0.1 + b), pc, lw * 0.9)
            p.poly((cx, cy + R * 0.25 + b, cx - R * 0.15, cy + R * 0.06 + b, cx + R * 0.15, cy + R * 0.06 + b),
                   fill=pc, outline=pc, width=1.0)

    # ---- the page ----------------------------------------------------------------------------
    def _draw(self):
        self.delete("all")
        c = getattr(self.app, "c", None)
        if not c:
            return
        self.configure(bg=c["bg"])
        W, H = self.winfo_width(), self.winfo_height()
        self._geo, self._btns, self._arrows, self._go_geo = {}, {}, [], None
        self._p = [AAPainter() for _ in WELCOME_CARDS]
        self._pb = [AAPainter() for _ in WELCOME_CARDS]
        self._pg = AAPainter()
        self._badge_box, self._go_box = {}, None
        if W < 80 or H < 80:
            return
        px, now, theme = self.px, time.perf_counter(), self.app.theme
        bg = PALETTES[theme]["bg"]           # the real page colour (on glass c["bg"] is the see-through key)
        glass = bool(getattr(self.app, "glass_on", False))
        anim = self._anim
        n = len(WELCOME_CARDS)

        def ent(delay, dur):                 # entrance progress, eased
            if not anim:
                return 1.0
            if self.enter_t0 is None:
                return 0.0
            k = max(0.0, min(1.0, (now - self.enter_t0 - delay) / dur))
            return 1 - (1 - k) ** 3
        dimv = max(0.0, min(1.0, self.dim.x))

        # heading
        e0 = ent(0.0, 0.5)
        hy = px(30) + (1 - e0) * px(18)
        self.create_text(W / 2, hy, text="Welcome to PRO Driver Updater", font=self._font("h1", px(27), True),
                         fill=blend(bg, blend(c["text"], c["muted"], 0.5 * dimv), e0))
        self.create_text(W / 2, hy + px(36), font=self._font("h2", px(14)),
                         text="What would you like to do today? Pick a card to get started.",
                         fill=blend(bg, c["muted"], ent(0.06, 0.5)))

        # card row
        top, bottom, gap = px(104), px(74), px(30)
        avail_h = max(px(220), H - top - bottom)
        cw = max(px(150), min(px(300), (W - px(28) - gap * (n - 1)) / n))
        ch = min(px(420), avail_h, cw * 1.36)
        xs = (W - (n * cw + (n - 1) * gap)) / 2
        cyb = top + avail_h / 2
        states = {}
        for i in range(n):
            a = self.sel[i].x
            a1 = max(0.0, min(1.0, a))
            hr = self.hov[i].x
            h = max(0.0, min(1.0, hr))
            others = dimv * (1 - a1)
            grey = others * (1 - 0.45 * h)
            s = 1 + 0.085 * a + 0.035 * hr - 0.05 * others
            lift = -px(10) * hr - px(4) * a
            states[i] = (a, a1, h, hr, grey, s, lift, ent(0.14 + 0.1 * i, 0.62))
        self._order = sorted(range(n), key=lambda k: (states[k][1], states[k][2]))
        for i in self._order:
            self._card(c, i, xs + i * (cw + gap) + cw / 2, cyb, cw, ch, states[i], bg, glass, theme)

        # the round button on the chosen card
        gi, gx = self.go_card, self.go.x
        if gi is not None and gx > 0.01 and gi in self._geo:
            x0, y0, x1, y1 = self._geo[gi]
            sg = gx * (1 + 0.1 * self.go_hov.x)
            Rg = px(31) * sg
            gcx, gcy = (x0 + x1) / 2, y1
            p = self._pg                                         # its own picture, over its card's
            reach = Rg + px(26)
            self._go_box = (gi, gcx - reach, gcy - reach, gcx + reach, gcy + reach)
            if anim and gx > 0.6 and not self.pressing:          # ripples running outwards
                for k in range(2):
                    f = (self.t * 0.75 + k * 0.5) % 1.0
                    rr = Rg + px(22) * f
                    p.oval(gcx - rr, gcy - rr, gcx + rr, gcy + rr,
                           outline=blend(self.GO_COLS[1], self.GO_COLS[0], f), width=max(1.0, px(3.2) * (1 - f)))
            if not glass:
                so = px(6) * sg
                p.oval(gcx - Rg - px(1), gcy - Rg + so, gcx + Rg + px(1), gcy + Rg + so,
                       fill="#000000", alpha=0.32 if theme == "dark" else 0.14)
            hot = 0.14 * self.go_hov.x
            p.radial(gcx, gcy, Rg, blend(self.GO_COLS[0], "#ffffff", hot), blend(self.GO_COLS[1], "#ffffff", hot),
                     gcx - Rg * 0.096, gcy - Rg * 0.16, 0.5)
            p.oval(gcx - Rg, gcy - Rg, gcx + Rg, gcy + Rg, outline=blend("#ffffff", self.GO_COLS[0], 0.3),
                   width=max(1.0, px(2.5) * sg))
            nx = px(2) * self.go_hov.x
            p.poly((gcx - Rg * 0.2 + nx, gcy - Rg * 0.33, gcx - Rg * 0.2 + nx, gcy + Rg * 0.33,
                    gcx + Rg * 0.38 + nx, gcy), fill="#ffffff", outline="#ffffff", width=max(1.0, px(1.5)))
            if gx > 0.5:
                self._go_geo = (gcx, gcy, Rg + px(4), gi)

        # hint under the cards while nothing is chosen
        hv = ent(0.5, 0.5) * (1 - dimv)
        if hv > 0.02:
            self.create_text(W / 2, H - px(22), font=self._font("hint", px(12)),
                             text="Click a card to choose it   ·   Arrow keys to switch   ·   Enter to open",
                             fill=blend(bg, c["muted"], hv))

        # The cards' art, under all the text. Each card's picture reaches halfway across the
        # gap to its neighbours (room for its shadow). The badge and round-button pictures go
        # on top and repeat the card beneath them, so their moving icons can be redrawn on
        # their own while the card stands still; while the card itself changes, they are
        # painted into its picture instead (no point painting them twice). Any picture whose
        # shapes haven't changed is kept. (Each picture goes to the very bottom, so the
        # topmost one is shown first.)
        clip = lambda x0, y0, x1, y1: (max(0, x0), max(0, y0), min(W, x1), min(H, y1))  # noqa: E731
        cbg, m = c["bg"], px(28)         # m: as far as a card's shadow reaches (further down: it drops)
        go = self._go_box if self._go_box and self._go_box[0] in self._geo else None
        boxes, moving = {}, set()
        for i, (x0, y0, x1, y1) in self._geo.items():
            if self._p[i].ops:
                left = (self._geo[i - 1][2] + x0) / 2 if i - 1 in self._geo else x0 - m
                right = (x1 + self._geo[i + 1][0]) / 2 if i + 1 in self._geo else x1 + m
                boxes[i] = clip(left, y0 - m, right, y1 + m + px(16))
                if self._art[i].stale(self._p[i], *boxes[i], cbg):
                    moving.add(i)
        if go:
            gi, *box = go
            if gi in moving:
                self._go_img.forget()
            else:
                self._go_img.show(AAPainter.joined(self._p[gi], self._pg), *clip(*box), cbg)
        for i in boxes:
            if i in moving:
                self._badge[i].forget()
            elif i in self._badge_box:
                self._badge[i].show(AAPainter.joined(self._p[i], self._pb[i]), *clip(*self._badge_box[i]), cbg)
        for i, box in boxes.items():
            on_top = AAPainter.joined(self._pb[i], *([self._pg] if go and go[0] == i else []))
            self._art[i].show(self._p[i], *box, cbg, extra=on_top)

    def _card(self, c, i, bx, by, cw, ch, st, bg, glass, theme):
        px = self.px
        spec = WELCOME_CARDS[i]
        a, a1, h, hr, grey, s, lift, e = st
        cy = by + lift + (1 - e) * px(64)
        x0, y0, x1, y1 = bx - cw * s / 2, cy - ch * s / 2, bx + cw * s / 2, cy + ch * s / 2
        W, Hc = x1 - x0, y1 - y0
        self._geo[i] = (x0, y0, x1, y1)
        if e < 0.01:
            return

        def col(cc):                         # greyed out (another card is chosen), faded in
            if grey > 0.003:
                lum = int(0.3 * int(cc[1:3], 16) + 0.59 * int(cc[3:5], 16) + 0.11 * int(cc[5:7], 16))
                cc = blend(cc, blend("#%02x%02x%02x" % (lum, lum, lum), bg, 0.5), 0.8 * grey)
            return cc if e >= 0.999 else blend(bg, cc, e)
        R = px(24) * s
        elev = max(0.0, min(1.3, max(hr, a)))
        p = self._p[i]                       # the card's art, painted anti-aliased

        # shadow (purple glow when chosen); none on glass, where it would smear
        if not glass:
            sh = blend(self.SHADOW[theme], "#8b5cf6", a1)
            under = 0.0                      # how dark the bigger layers already made it
            for k in (3, 2, 1, 0):
                grow = px(2 + 4 * k) * (0.7 + 0.5 * elev)
                dy = px(3 + 2 * k) * (0.6 + 0.8 * elev) * (1 - 0.6 * a1)
                alpha = (0.06 + 0.08 * elev + 0.1 * a1) * (1 - k / 4) * (1 - 0.6 * grey)
                if theme == "light":
                    alpha *= 0.8
                alpha *= e
                if alpha > under:            # each layer tops the darkness up to its own level
                    inset = px(3)            # (only the ring the card doesn't cover is painted)
                    p.rrect(x0 - grow, y0 - grow + dy, x1 + grow, y1 + grow + dy, R + grow * 2,
                            fill=sh, alpha=1 - (1 - alpha) / (1 - under),
                            hole=(x0 + inset, y0 + inset, x1 - inset, y1 - inset, R))
                    under = alpha

        # body (purple when chosen) and the header with its V-shaped bottom
        surf = c["surface"]
        st_top, st_bot = self.SEL_COLS[theme]
        b_top, b_bot = blend(surf, st_top, a1), blend(surf, st_bot, a1)
        p.vgrad(x0, y0, x1, y1, R, col(b_top), col(b_bot))
        hh = Hc * 0.36
        lighten = 0.14 * a1 + 0.07 * h
        h_top = blend(self.HEAD_COLS[0], "#ffffff", lighten)
        h_bot = blend(self.HEAD_COLS[1], "#ffffff", lighten)
        yv, yb, mx = y0 + hh * 0.62, y0 + hh, (x0 + x1) / 2
        p.vgrad(x0, y0, x1, yb, R, col(h_top), col(h_bot), vee=(yv, yb, mx))
        k = hh * 0.16                       # a lighter chevron along the V
        stripe = col(blend(blend(h_top, h_bot, 0.72), "#ffffff", 0.16))
        p.poly((x0, yv - k, mx, yb - k, x1, yv - k, x1, yv, mx, yb, x0, yv), fill=stripe)
        edge = blend(c["border"], "#a78bfa", 0.55 * max(h, a1))
        p.rrect(x0, y0, x1, y1, R, outline=col(edge), width=max(1.0, px(1.2)))

        # the icon in its circle. Its own small picture over the card's, as the icon keeps
        # moving while the rest of the card stands still.
        Rc = min(W * 0.17, Hc * 0.125)
        ccy = y0 + hh * 0.8 - px(3) * max(0.0, max(hr, a))
        body_at = blend(b_top, b_bot, max(0.0, min(1.0, (ccy - y0) / Hc)))
        live = max(h, a1)
        cut = Rc + px(6) * s
        pb = self._pb[i]
        reach = cut + px(9)
        self._badge_box[i] = (mx - reach, ccy - reach, mx + reach, ccy + reach)
        if live > 0.02:                      # a glow ring grows round it
            gr = cut + px(5) * live
            pb.oval(mx - gr, ccy - gr, mx + gr, ccy + gr,
                    outline=col(blend(h_bot, "#ffffff", 0.45)), width=max(1.0, px(2) * live))
        pb.oval(mx - cut, ccy - cut, mx + cut, ccy + cut, fill=col(body_at),
                outline=col(blend(body_at, "#000000", 0.18)), width=max(1.0, px(1)))
        outer, inner = spec["fill"]
        pb.radial(mx, ccy, Rc, col(outer), col(inner), mx - Rc * 0.108, ccy - Rc * 0.18, 0.45)
        self._icon(pb, spec["icon"], mx, ccy, Rc, i, col, live, (grey, e, bg))

        # dots (which card) and arrows to the neighbours, on the chosen card
        if a1 > 0.02:
            on = blend(h_top, "#ffffff", a1)
            off_c = blend(h_top, "#ffffff", 0.45 * a1)
            dy_ = y0 + px(16) * s
            for j in range(len(WELCOME_CARDS)):
                dx_ = mx + (j - (len(WELCOME_CARDS) - 1) / 2) * px(14) * s
                if j == i:
                    p.rrect(dx_ - px(7) * s, dy_ - px(3) * s, dx_ + px(7) * s, dy_ + px(3) * s,
                            px(3) * s, fill=on)
                else:
                    rr = px(3) * s
                    p.oval(dx_ - rr, dy_ - rr, dx_ + rr, dy_ + rr, fill=off_c)
            for d, ax in ((-1, x0 + px(20) * s), (1, x1 - px(20) * s)):
                hot = self.arrow_hover == d
                sz = px(7) * s * (1.25 if hot else 1.0)
                acol = blend(h_top, "#ffffff", a1 * (1.0 if hot else 0.75))
                p.line((ax - d * sz * 0.5, ccy - sz, ax + d * sz * 0.5, ccy, ax - d * sz * 0.5, ccy + sz),
                       acol, max(2.0, px(2.5)))
                if a1 > 0.5:
                    self._arrows.append((ax - px(16), ccy - px(20), ax + px(16), ccy + px(20), d))

        # Start button outline (fades out when chosen); its label is text, added below
        bh = max(px(26) * s, min(px(40) * s, Hc * 0.085))
        by1 = y1 - Hc * 0.075
        by0 = by1 - bh
        bw = W * 0.38
        vis = 1 - a1
        if vis > 0.02:
            bhov = max(0.0, min(1.0, self.btn_hov[i].x))
            body_b = blend(b_top, b_bot, (by0 - y0) / Hc)
            fill = blend(body_b, c["accent"], bhov)
            line = blend(c["muted"], c["accent"], max(bhov, 0.6 * h))
            p.rrect(mx - bw / 2, by0, mx + bw / 2, by1, px(9) * s,
                    fill=col(blend(body_b, fill, vis)), outline=col(blend(body_b, line, vis)),
                    width=max(1.0, px(1.5)))

        # title and description
        tcol = col(blend(c["text"], "#ffffff", a1))
        ty = ccy + cut + Hc * 0.07
        self.create_text(mx, ty, text=spec["title"], font=self._font(f"t{i}", W * 0.064, True), fill=tcol)
        dtop = ty + Hc * 0.05
        key = (i, int(W), int(by0 - dtop))
        size = self._fit.get(key)
        dcol = col(blend(c["muted"], "#ede9fe", a1))
        wrap = W * 0.8
        if size is None:                     # largest size whose lines fit above the button
            size = max(px(10.5), W * 0.044)
            while size > px(9):
                item = self.create_text(mx, dtop, text=spec["text"], width=wrap, justify="center", anchor="n",
                                        font=self._font(f"d{i}", size))
                bb = self.bbox(item)
                self.delete(item)
                if not bb or bb[3] <= by0 - px(8) * s:
                    break
                size -= max(1.0, px(1))
            if len(self._fit) > 400:
                self._fit.clear()
            self._fit[key] = size
        self.create_text(mx, dtop, text=spec["text"], width=wrap, justify="center", anchor="n",
                         font=self._font(f"d{i}", size), fill=dcol)

        # Start button's label (fades out when chosen) / the caption over the round button
        if vis > 0.02:
            bhov = max(0.0, min(1.0, self.btn_hov[i].x))
            body_b = blend(b_top, b_bot, (by0 - y0) / Hc)
            txt = blend(c["text"], "#ffffff", bhov)
            self.create_text(mx, (by0 + by1) / 2, text="Start", font=self._font(f"b{i}", W * 0.046, True),
                             fill=col(blend(body_b, txt, vis)))
            if vis > 0.5:
                self._btns[i] = (mx - bw / 2, by0, mx + bw / 2, by1)
        if self.go_card == i:
            gv = max(0.0, min(1.0, self.go.x)) * a1
            if gv > 0.02:
                body_b = blend(b_top, b_bot, (by0 - y0) / Hc)
                cap_y = min((by0 + by1) / 2 - px(4) * s, y1 - px(70) * s)   # clear of the button's ripples
                self.create_text(mx, cap_y, text=spec["go"],
                                 font=self._font(f"g{i}", W * 0.042, True), fill=blend(body_b, "#ffffff", gv))


class GlassCatcher:
    """Frosted-glass helper. In glass mode every background-coloured pixel is see-through,
    and Windows also lets the mouse fall *through* those pixels to whatever is behind the
    app. That used to be avoided by painting clickable areas (sidebar rows, the top drag
    bars, the inside of pill buttons) one shade off the background - which showed as solid
    boxes over the glass.

    Instead, this is an invisible window kept directly behind the app (alpha 1/255: not
    visible, but Windows still hit-tests it). A click or hover that falls through a
    see-through pixel lands here and is handed to the app widget under the pointer, so
    every pixel can be truly transparent and still clickable."""

    GW_HWNDNEXT = 2
    WS_EX_TOOLWINDOW, WS_EX_NOACTIVATE = 0x00000080, 0x08000000
    SWP_KEEP_BELOW = 0x0001 | 0x0002 | 0x0010            # NOSIZE | NOMOVE | NOACTIVATE

    def __init__(self, app):
        self.app = app
        u = self.u = ctypes.WinDLL("user32")
        for name, res, args in (("GetParent", ctypes.c_void_p, [ctypes.c_void_p]),
                                ("GetWindow", ctypes.c_void_p, [ctypes.c_void_p, ctypes.c_uint]),
                                ("GetWindowLongPtrW", ctypes.c_ssize_t, [ctypes.c_void_p, ctypes.c_int]),
                                ("SetWindowLongPtrW", ctypes.c_ssize_t,
                                 [ctypes.c_void_p, ctypes.c_int, ctypes.c_ssize_t]),
                                ("SetWindowPos", ctypes.c_int, [ctypes.c_void_p, ctypes.c_void_p] +
                                 [ctypes.c_int] * 4 + [ctypes.c_uint]),
                                ("SetForegroundWindow", ctypes.c_int, [ctypes.c_void_p]),
                                ("GetForegroundWindow", ctypes.c_void_p, [])):
            f = getattr(u, name)
            f.restype, f.argtypes = res, args
        top = self.top = tk.Toplevel(app)
        top.overrideredirect(True)
        top.configure(bg="#000000", highlightthickness=0, bd=0)
        top.attributes("-alpha", 0.01)               # invisible, yet still receives the mouse
        top.update_idletasks()
        self.hwnd = u.GetParent(top.winfo_id())
        self.main = u.GetParent(app.winfo_id())
        ex = u.GetWindowLongPtrW(self.hwnd, -20)
        u.SetWindowLongPtrW(self.hwnd, -20, ex | self.WS_EX_TOOLWINDOW | self.WS_EX_NOACTIVATE)
        self._last_press = None                      # (time, x, y, widget) for double-click detection
        self.target = None                           # widget the pointer is "over"
        self.pressed = None                          # widget that got the button press (implicit grab)
        for seq, fn in (("<Motion>", self._motion), ("<Leave>", self._leave),
                        ("<ButtonPress-1>", lambda e: self._press(e, 1)),
                        ("<ButtonRelease-1>", lambda e: self._release(e, 1)),
                        ("<ButtonPress-3>", lambda e: self._press(e, 3)),
                        ("<ButtonRelease-3>", lambda e: self._release(e, 3)),
                        ("<MouseWheel>", self._wheel)):
            top.bind(seq, fn)
        self.sync()

    # ---- keep it exactly behind the app ----------------------------------------------
    def sync(self):
        a = self.app
        try:
            if a.state() in ("iconic", "withdrawn") or not a.winfo_viewable():
                if self.top.state() != "withdrawn":
                    self.top.withdraw()          # never leave an invisible click-catcher on screen
                return
            if self.top.state() == "withdrawn":
                self.top.deiconify()
            geo = f"{a.winfo_width()}x{a.winfo_height()}+{a.winfo_rootx()}+{a.winfo_rooty()}"
            if self.top.geometry() != geo:
                self.top.geometry(geo)
        except tk.TclError:
            return
        self.keep_below()

    def keep_below(self):
        """Directly under the app in the stacking order, so nothing else sits in between."""
        try:
            if self.u.GetWindow(self.main, self.GW_HWNDNEXT) != self.hwnd:
                self.u.SetWindowPos(self.hwnd, self.main, 0, 0, 0, 0, self.SWP_KEEP_BELOW)
        except Exception:
            pass

    def destroy(self):
        try:
            self.top.destroy()
        except tk.TclError:
            pass

    # ---- which app widget is under a screen point ------------------------------------
    def widget_at(self, X, Y):
        w = self.app
        while True:
            hit = None
            try:
                kids = w.winfo_children()
            except tk.TclError:
                return w
            for ch in kids:                           # lowest first: the last match is on top
                try:
                    if ch.winfo_class() == "Toplevel" or not ch.winfo_ismapped():
                        continue
                    x0, y0 = ch.winfo_rootx(), ch.winfo_rooty()
                    if x0 <= X < x0 + ch.winfo_width() and y0 <= Y < y0 + ch.winfo_height():
                        hit = ch
                except tk.TclError:
                    continue
            if hit is None:
                return w
            w = hit

    def _send(self, w, seq, X, Y, **kw):
        try:
            w.event_generate(seq, x=X - w.winfo_rootx(), y=Y - w.winfo_rooty(),
                             rootx=X, rooty=Y, **kw)
        except tk.TclError:
            pass

    def _retarget(self, w, X, Y):
        if w is self.target:
            return
        if self.target is not None:
            self._send(self.target, "<Leave>", X, Y)
        self.target = w
        self._send(w, "<Enter>", X, Y)
        try:
            cur = str(w.cget("cursor"))
        except (tk.TclError, AttributeError):
            cur = ""
        try:
            self.top.configure(cursor=cur or "arrow")
        except tk.TclError:
            pass

    # ---- forwarded mouse events --------------------------------------------------
    def _motion(self, e):
        X, Y = e.x_root, e.y_root
        if self.pressed is not None and not (e.state & 0x0700):
            self.pressed = None                       # the release went elsewhere (e.g. a window drag)
        w = self.pressed or self.widget_at(X, Y)
        self._retarget(w, X, Y)
        self._send(w, "<Motion>", X, Y, state=e.state)

    def _leave(self, _e):
        if self.target is not None and self.pressed is None:
            try:
                X, Y = self.app.winfo_pointerxy()
            except tk.TclError:
                X = Y = 0
            t = self.target
            self.target = None
            try:
                inside = (t.winfo_rootx() <= X < t.winfo_rootx() + t.winfo_width() and
                          t.winfo_rooty() <= Y < t.winfo_rooty() + t.winfo_height())
            except tk.TclError:
                inside = False
            # Still inside the same widget: the pointer only moved onto one of its solid pixels
            # (for example the hover highlight that was just drawn under it), and that widget now
            # gets the real mouse events. Sending <Leave> here would remove the highlight, making
            # the pixel see-through again - an endless hover on/off loop.
            if not inside:
                self._send(t, "<Leave>", X, Y)

    def _press(self, e, n):
        X, Y = e.x_root, e.y_root
        if n == 1 and self._is_double(e):
            return self._double(e)
        try:
            if self.u.GetForegroundWindow() != self.main:
                self.u.SetForegroundWindow(self.main)   # clicking the glass activates the app
        except Exception:
            pass
        w = self.widget_at(X, Y)
        self.pressed = w
        self._retarget(w, X, Y)
        self._send(w, f"<ButtonPress-{n}>", X, Y, state=e.state, time=e.time)

    def _is_double(self, e):
        """Second press within Windows' double-click time and distance of the first one.
        Detected here because Tk can't pair the presses up: the first may start a window
        drag, which takes its release."""
        X, Y = e.x_root, e.y_root
        w = self.widget_at(X, Y)
        last, self._last_press = self._last_press, (e.time, X, Y, w)
        if not last:
            return False
        try:
            dt = self.u.GetDoubleClickTime()
            dx, dy = self.u.GetSystemMetrics(36), self.u.GetSystemMetrics(37)   # SM_CX/CYDOUBLECLK
        except Exception:
            dt, dx, dy = 500, 4, 4
        t0, x0, y0, w0 = last
        if w is w0 and 0 <= (e.time - t0) <= dt and abs(X - x0) <= dx and abs(Y - y0) <= dy:
            self._last_press = None                  # a third click starts a new pair
            return True
        return False

    def _double(self, e):
        """A double-click on the glass: the widget gets <<GlassDouble>> (the drag areas
        maximise / restore on it) instead of a second press that would start another drag."""
        X, Y = e.x_root, e.y_root
        w = self.widget_at(X, Y)
        self.pressed = None
        self._send(w, "<<GlassDouble>>", X, Y)

    def _release(self, e, n):
        X, Y = e.x_root, e.y_root
        w = self.pressed or self.widget_at(X, Y)
        self.pressed = None
        self._send(w, f"<ButtonRelease-{n}>", X, Y, state=e.state, time=e.time)

    def _wheel(self, e):
        X, Y = e.x_root, e.y_root
        self._send(self.widget_at(X, Y), "<MouseWheel>", X, Y, delta=e.delta, state=e.state)


class PageProgress:
    """One page's own progress bar, % and status message. Only the open page's bar is
    on screen; a page's task keeps updating its own bar while you look at other pages."""

    DEFAULT = {"Drivers": "Ready."}

    def __init__(self, app, title):
        self.app, self.title = app, title
        self.pct = ""
        self.status = self.DEFAULT.get(title, "Ready.")
        self.bar = ModernProgress(app.prog_box, height=app.px(12), thick=app.px(8),
                                  on_percent=self._on_percent)
        if getattr(app, "c", None):
            self.apply_colors(app.c)

    def apply_colors(self, c):
        self.bar.set_colors(bg=c["bg"], trough=c["surface2"], fill=c["accent"],
                            good=c["good"], bad=c["bad"])

    def _on_percent(self, text):
        self.pct = text
        if self.app._shown_progress is self:
            self.app.pct_lbl.configure(text=self.shown_pct())

    def shown_pct(self):
        """The % beside the status line: none on pages that show no bar."""
        return "" if self.title in self.app.BARLESS_PAGES else self.pct

    def set_status(self, text):
        self.status = text
        if self.app._shown_progress is self:
            self.refresh()

    def refresh(self):
        app = self.app
        owner = app._task_owner
        if app.busy and owner and owner != self.title:      # another page's task is running
            text = f"Busy: a task is running on the {owner} page. This page is ready when it finishes."
        else:
            text = self.status
        app.status_lbl.configure(text=text)
        app.pct_lbl.configure(text=self.shown_pct())


class _StatusRouter:
    """Stands in for the old shared status StringVar: status.set(text) goes to the page
    whose task is running, or to the open page when nothing runs."""

    def __init__(self, app):
        self.app = app

    def _target(self):
        app = self.app
        return app._page(app._task_owner or app._current_page())

    def set(self, text):
        self._target().set_status(text)

    def get(self):
        return self._target().status


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_WINDOW_TITLE)
        try:                                    # every size: Windows picks the sharpest one
            self._app_icons = [tk.PhotoImage(data=APP_ICON_PNG[s]) for s in sorted(APP_ICON_PNG, reverse=True)]
            self.iconphoto(True, *self._app_icons)
        except Exception:
            pass
        self._ui_scale = max(1.0, self.winfo_fpixels("1i") / 96.0)
        setup_fonts(self)
        height = min(self.px(820), self.winfo_screenheight() - self.px(90))
        width = min(self.px(1300), self.winfo_screenwidth() - self.px(40))
        self.geometry(f"{width}x{height}")
        self.minsize(min(self.px(1080), width), min(self.px(640), height))

        self.ui_queue = queue.Queue()
        self._task_thread, self._task_critical, self._task_idle = None, False, 0
        self._error_seen = {}
        self.report_callback_exception = lambda t, v, tb: self.report_error("a click or timer", t, v, tb)
        self.protocol("WM_DELETE_WINDOW", self.close_app)
        self.scheduled_run = False   # started by the automatic-check task (see main)
        self.tray = None             # notification-area icon (see ensure_tray)
        self.after(8000, _PillDiskCache.save)                # pills drawn at start, for next time
        self.bind("<Unmap>", self._on_unmap, add="+")
        self.after(1200, self.sync_tray)
        self.busy = False
        self.updates = {}       # iid -> update dict
        self.selected = set()   # iids that are ticked
        self.intel_info = None  # latest Intel Wi-Fi package info, if fetched
        self.intel_adapters = []  # Intel Wi-Fi adapters found by the last scan
        self.settings = load_settings()
        self.theme = self.settings["theme"]
        self.glass_ok = glass_supported()
        self.glass_on = False
        self.glass_failed = False
        self.catcher = None                     # GlassCatcher while frosted glass is on
        self._round_notebooks = []              # inner tab controls that draw a card-like border
        self._cards = []        # bordered tk.Frames that need recolouring
        self.pkg_tabs = []      # software-check tabs
        self.intel_adapter_var = tk.StringVar(value="Not scanned yet.")
        self.intel_installed_var = tk.StringVar(value="-")
        self.intel_latest_var = tk.StringVar(value="-")
        self.intel_status_var = tk.StringVar(value="")

        self._build()
        self.after(100, self._pump)     # nothing scans until a Scan button is pressed

    def px(self, n):
        return int(round(n * self._ui_scale))

    # ---- layout -----------------------------------------------------------
    def _build(self):
        px = self.px
        self.style = ttk.Style(self)
        self.style.theme_use("clam")
        for tab_style in ("TNotebook.Tab", "Top.TNotebook.Tab"):
            self.style.layout(tab_style, [])    # PillTabs draws the tab buttons instead

        shell = ttk.Frame(self, style="App.TFrame")
        shell.pack(fill="both", expand=True)

        # ---- left sidebar: brand, navigation, status ----
        # The sidebar column (page-coloured) holds a floating purple panel with rounded corners;
        # everything in the sidebar lives in that panel.
        side = ttk.Frame(shell, style="SideOuter.TFrame", width=px(252))
        self.side = side
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        side.bind("<Configure>", lambda e: self._fit_tagline() if hasattr(self, "tagline") else None, add="+")
        m = px(self.SIDE_MARGIN)
        panel = ttk.Frame(side, style="Side.TFrame")
        panel.place(x=m, y=m, relwidth=1, width=-m, relheight=1, height=-2 * m)
        self.side_panel = panel
        self._shell = shell
        self._divider = ttk.Frame(shell, style="App.TFrame", width=1)    # invisible spacer, kept as a layout anchor
        self._divider.pack(side="left", fill="y")
        self._rail = ttk.Frame(shell, style="SideOuter.TFrame", width=px(72))   # holds the rail's space while the sidebar floats
        self._edge = ttk.Frame(panel, style="Divider.TFrame")
        if not self.SIDE_RADIUS:                       # flush panel: a hairline divides it from the page
            self._edge.place(relx=1.0, x=-1, y=0, width=1, relheight=1.0)
        self.frameless = False
        self._drag_strips = []
        self._hover_open, self._hover_in, self._hover_out = False, 0, 0
        self._side_anim, self.busy_dialog = None, False
        self._side_dim = 0.0                           # sidebar greyed out (Welcome card chosen)
        side = panel                                   # the brand, list and Settings go in the panel

        brand = ttk.Frame(side, style="Side.TFrame", padding=(px(14), px(28), px(12), px(18)))
        brand.pack(fill="x")
        self._logo_cache = {}
        self.logo_lbl = SideLogo(brand, px)
        self.logo_lbl.pack(anchor="w")
        self.brand = brand
        self.tagline = ttk.Label(brand, text="Keep your PC up to date", style="SideMuted.TLabel")
        self.tagline.pack(anchor="w", pady=(px(2), 0))
        self.hamburger = HamburgerButton(brand, px, self.toggle_sidebar)
        self.hamburger.pack(anchor="w", pady=(px(12), 0))
        self.sidebar_compact = False
        self._layout_compact = False

        foot = ttk.Frame(side, style="SideFoot.TFrame", padding=(0, px(4), 0, 0))
        foot.pack(side="bottom", fill="x")
        self.foot = foot
        # (The Administrator status is shown in Settings > About, not in the sidebar.)

        # ---- main area ----
        main = ttk.Frame(shell, style="App.TFrame", padding=(px(26), px(22), px(26), px(12)))
        # Placed (not packed) right of the sidebar, so the sidebar slide can *move* the page
        # instead of resizing it every frame (a full relayout of the page, 15-40 ms a frame).
        self._main = main
        main.place(x=px(252) + 1, y=0, relheight=1, relwidth=1, width=-(px(252) + 1))
        title_row = ttk.Frame(main, style="App.TFrame")
        self.title_row = title_row
        self.title_icon = IconCanvas(title_row, px)     # (kept for its pictures; not shown in the header)
        self.page_title = ttk.Label(title_row, text="Drivers", style="Page.TLabel")
        self.page_title.pack(side="left")
        self.page_sub = ttk.Label(main, text="", style="Muted.TLabel")
        self.page_sub.pack(anchor="w", pady=(px(8), 0))
        title_row.pack(anchor="w", pady=(px(2), px(14)))

        # Pages: Drivers + software checks. The sidebar picks the page.
        self.win_controls = WindowControls(shell, px, self)     # shown only when the title bar is gone
        # height: a small *minimum*. By default a Notebook asks for its tallest page (Monitor),
        # which squeezed the progress bar, status line and log off the bottom of the window.
        # The notebook still expands to fill all the free space.
        top = PageNotebook(main, style="Top.TNotebook", height=px(300))
        top.before_switch = self._page_push_prepare     # page switches fade (see CoverFade)
        self._page_fade, self._orb_fade = CoverFade(self), CoverFade(self)
        # 1 ms timer precision for as long as the app runs: every animation here is paced by
        # Tk's after(), which otherwise fires in ~15.6 ms steps (uneven 16/31 ms frames).
        # Since Windows 10 2004 this only affects this app's own timers.
        self._hires_timer(True)
        self._hires_keep = True
        self.top_nb = top
        self.side_nav = SideNav(side, top, px, headers={2: "SOFTWARE", 7: "TOOLS"}, skip=("Settings",))
        self.side_nav.grad = ("sidebar", "sidebar2")    # the list carries the purple-to-pink fade
        self.side_nav.pack(fill="both", expand=True)    # takes what is left; scrolls if short
        # Settings lives at the very bottom of the sidebar, on the pink end
        self.foot_nav = SideNav(foot, top, px, only=("Settings",))
        self.foot_nav.grad = ("sidebar2", "sidebar2")
        self.side_who = SideWho(foot, px)
        self.side_who.pack(side="bottom", fill="x", pady=(px(4), 0))
        self.foot_nav.pack(fill="x")
        top.pack(fill="both", expand=True)
        self.welcome = WelcomePage(self, top)        # landing page, first in the sidebar
        top.add(self.welcome, text="Welcome")
        self.dashboard = DashboardTab(self, top)
        top.add(self.dashboard, text="Dashboard")
        page = ttk.Frame(top, style="App.TFrame", padding=(0, px(6), 0, 0))
        self.drivers_page = page
        top.add(page, text="Drivers")

        # The results panel (as in the mockup): updates grouped by device, the installed
        # drivers, and the Intel Wi-Fi check. The status card and tabs below are still built
        # (the page's code keeps them up to date) but not shown: the panel reads the same state.
        self.drv_src = DriverResults(self)
        self.drv_panel = ResultsPanel(page, self, self.drv_src, "Driver updates", self.drv_src.tabs(),
                                      placeholder="Search drivers")
        self.drv_panel.pack(fill="both", expand=True)

        # Status card: one sentence about where things stand, and the one action that fits
        # (Scan now, Install N drivers, Rescan...). See _drv_render. (Not shown; see above.)
        hero = tk.Frame(page, highlightthickness=1, bd=0)
        self._cards.append(hero)
        hin = ttk.Frame(hero, style="Card.TFrame", padding=(px(18), px(16), px(18), px(16)))
        hin.pack(fill="both", expand=True)
        self.hero_icon = StatusIcon(hin, px)
        self.hero_icon.pack(side="left")
        htext = ttk.Frame(hin, style="Card.TFrame")
        htext.pack(side="left", fill="x", expand=True, padx=(px(16), px(12)))
        self.hero_title = ttk.Label(htext, text="", style="HeroTitle.TLabel")
        self.hero_title.pack(anchor="w")
        self.hero_sub = ttk.Label(htext, text="", style="CardSub.TLabel")
        self.hero_sub.pack(anchor="w", pady=(px(2), 0))
        self.hero_btns = ttk.Frame(hin, style="Card.TFrame")
        self.hero_btns.pack(side="right")
        self.btn_install = GradientButton(self.hero_btns, text="Install selected", style="Accent.TButton",
                                          command=self.start_install)
        self.btn_scan = GradientButton(self.hero_btns, text="Scan now", style="Accent.TButton",
                                       command=self.start_scan)
        self._drv = {"state": "new", "prev": "new", "n": 0, "installed": 0, "at": None, "k": 0}
        self._drv_failed = {}            # update id -> reason, from the last install
        self._drv_job = None

        # Segmented tabs: Updates / Installed / Intel Wi-Fi
        nb = ttk.Notebook(page)
        self._round_notebooks.append(nb)          # rounded corners like the cards (see apply_theme)
        nb.bind("<<NotebookTabChanged>>",
                lambda _e, n=nb: round_card_corners(n, self.c, self.px, flush=True) if getattr(self, "c", None) else None,
                add="+")
        tabrow = ttk.Frame(page, style="App.TFrame")
        self.restore_var = tk.BooleanVar(value=True)
        self.seg_tabs = SegmentedTabs(tabrow, nb, px)
        self.seg_tabs.pack(side="left")

        # Tab 1: available updates
        t1 = ttk.Frame(nb, style="Card.TFrame")
        nb.add(t1, text="Updates")
        self.drv_list = DriverList(t1, self, self.restore_var, self._toggle,
                                   lambda: self._set_all(len(self.selected) < len(self.updates)))
        self.drv_list.pack(fill="both", expand=True, padx=1, pady=1)

        # Tab 2: installed drivers
        t2 = ttk.Frame(nb, style="Card.TFrame")
        nb.add(t2, text="Installed")
        ibar = ttk.Frame(t2, style="Card.TFrame", padding=(px(16), px(12), px(20), px(12)))
        ibar.pack(fill="x")
        self.inst_box = tk.Frame(ibar, highlightthickness=1, bd=0)     # search field
        self.inst_box.pack(side="left")
        self.inst_mag = tk.Canvas(self.inst_box, width=px(34), height=px(32), highlightthickness=0, bd=0)
        self.inst_mag.pack(side="left")
        self.inst_query = tk.StringVar()
        self.inst_entry = tk.Entry(self.inst_box, textvariable=self.inst_query, relief="flat", bd=0,
                                   width=34, font=(FONT, 10))
        self.inst_entry.pack(side="left", ipady=px(5), padx=(0, px(10)))
        self.inst_hint = tk.Label(self.inst_box, text="Search drivers, makers or versions", bd=0,
                                  font=(FONT, 10), cursor="xterm")
        self.inst_hint.bind("<Button-1>", lambda _e: self.inst_entry.focus_set())
        self.inst_query.trace_add("write", lambda *_: self._inst_search())
        self.inst_entry.bind("<Escape>", lambda _e: self.inst_query.set(""))
        self.inst_toggle = ttk.Label(ibar, text="Expand all", style="CardLink.TLabel", cursor="hand2")
        self.inst_toggle.pack(side="right")
        self.inst_toggle.bind("<Button-1>", lambda _e: self._inst_toggle_all())
        ttk.Frame(t2, style="Divider.TFrame", height=1).pack(fill="x")
        self.inst_list = InstalledList(t2, self)
        self.inst_list.pack(fill="both", expand=True, padx=1, pady=(0, 1))
        self.inst_list.set_empty("search", "No scan yet",
                                 "Scan your drivers to list everything installed on this PC.")
        # Whatever changes the (hidden) list, card or tab counts also redraws the results panel.
        for obj, names in ((self.drv_list, ("set_rows", "set_status", "clear_status", "set_empty", "set_loading")),
                           (self.inst_list, ("set_items", "set_empty", "set_loading"))):
            for name in names:
                def wrapped(*a, _f=getattr(obj, name), **k):
                    out = _f(*a, **k)
                    self._drv_panel_sync()
                    return out
                setattr(obj, name, wrapped)
        _set_count = self.seg_tabs.set_count

        def set_count(index, text, kind=None):
            self.drv_src.counts[index] = text
            _set_count(index, text, kind)
            self._drv_panel_sync()
        self.seg_tabs.set_count = set_count

        # Tab 3: Intel Wi-Fi (shown inside the results panel, in place of its list)
        nb.add(ttk.Frame(nb), text="Intel Wi-Fi")
        t3 = ttk.Frame(self.drv_panel, style="Card.TFrame", padding=(px(34), px(24)))
        self.intel_body = t3
        t3.columnconfigure(0, weight=1)
        self._intel_scanned, self._intel_latest, self._intel_manual_open = False, None, False
        self.intel_card = IntelCompare(t3, px)          # adapter, status, installed -> latest
        self.intel_card.grid(row=0, column=0, sticky="ew")
        self.intel_status_lbl = ttk.Label(
            t3, textvariable=self.intel_status_var, style="CardMuted.TLabel",
            wraplength=px(760), justify="left")
        self.intel_status_lbl.grid(row=1, column=0, sticky="w", pady=(px(16), px(16)))
        bf = ttk.Frame(t3, style="Card.TFrame")
        bf.grid(row=2, column=0, sticky="w")
        self.btn_intel_install = GradientButton(
            bf, text="Download and install", style="Accent.TButton",
            command=self.start_intel_install, state="disabled")
        self.btn_intel_install.pack(side="left")
        self.btn_intel_open = GradientButton(bf, text="Open Intel's download page",
                                             command=lambda: webbrowser.open(INTEL_PAGE))
        self.btn_intel_open.pack(side="left", padx=px(10))

        # Manual check, folded behind a link: Intel's site blocks automated requests, so
        # the user can type the version shown on Intel's page and the app compares it.
        self.intel_manual_link = ttk.Label(
            t3, text="Intel's site blocked the check? Enter the version yourself",
            style="CardLink.TLabel", cursor="hand2")
        self.intel_manual_link.grid(row=3, column=0, sticky="w", pady=(px(20), 0))
        self.intel_manual_link.bind("<Button-1>", lambda _e: self._intel_toggle_manual())
        mf = ttk.Frame(t3, style="Card.TFrame")
        self.intel_manual_frame = mf                     # gridded at row 4 by _intel_refresh
        ttk.Label(mf, text="Version on Intel's page", style="CardText.TLabel").pack(
            side="left", padx=(0, px(12)))
        self.intel_manual_var = tk.StringVar()
        manual_entry = ttk.Entry(mf, textvariable=self.intel_manual_var, width=14)
        manual_entry.pack(side="left")
        manual_entry.bind("<Return>", lambda _e: self.compare_intel_manual())
        GradientButton(mf, text="Compare", command=self.compare_intel_manual).pack(
            side="left", padx=px(10))

        # The Drivers scan screen (like Quick clean's): it covers the page until a scan has run
        self._drv_steps, self._drv_cancel = {}, threading.Event()
        self.drv_orb = DriverScanOrb(self, page)
        self.drv_orb.place(x=0, y=0, relwidth=1, relheight=1)
        self.drv_orb.kick()

        # Software tabs (Programs, Python, .NET, Visual C++)
        for spec in package_tab_specs():
            tab = ProgramsTab(self, top, **spec)     # same updater layout, own logo + wording
            top.add(tab, text=spec["title"])
            self.pkg_tabs.append(tab)
        # Cleaner and Junk share one page: Quick clean and Deep scan
        self.cleanup = CleanupPage(self, top)
        top.add(self.cleanup, text="Cleanup")
        self.cleaner, self.junk = self.cleanup.cleaner, self.cleanup.junk
        self.uninstaller = UninstallTab(self, top)
        top.add(self.uninstaller, text="Uninstaller")
        self.shutdown_tab = ShutdownTab(self, top)
        top.add(self.shutdown_tab, text="Shutdown Scheduler")
        self.startup = StartupTab(self, top)        # under TOOLS, right after Shutdown Scheduler
        top.add(self.startup, text="Startup Apps")
        self.monitor_tab = MonitorTab(self, top)
        top.add(self.monitor_tab, text="Monitor")
        self.settings_tab = SettingsTab(self, top)
        top.add(self.settings_tab, text="Settings")
        self.palette = CommandPalette(self)            # Ctrl+K from anywhere
        self.bind_all("<Control-k>", self.palette.toggle)
        self.bind_all("<Control-K>", self.palette.toggle)
        for i in range(9):                                # Ctrl+1..9: the sidebar's pages, top down
            self.bind_all(f"<Control-Key-{i + 1}>", lambda _e, i=i: self._key_page(i))
        # (on the window's own tag, which runs before Tk's Tab-to-next-widget on "all")
        self.bind("<Control-Tab>", lambda _e: self._key_page_step(1))
        self.bind("<Control-Shift-Tab>", lambda _e: self._key_page_step(-1))
        self.bind_all("<F5>", lambda _e: self._key_scan())
        self.bind_all("<Control-f>", lambda _e: self._key_search())
        self.bind_all("<Control-F>", lambda _e: self._key_search())
        self.alerts = AlertWatcher(self)                # CPU / memory / heat / disk alerts
        self.alerts.on_sensors(self.monitor_tab.show_sensors)
        self.side_nav.refresh()
        self.foot_nav.refresh()
        self.seg_tabs.refresh()
        top.bind("<<NotebookTabChanged>>", self._on_nav_change, add="+")
        self._on_nav_change()

        # Progress + status: each page that runs tasks has its own bar, % and status line
        # (PageProgress), shown only while that page is open. Pages with nothing to run
        # (Settings, Monitor, Shutdown Scheduler) show none. self.status routes the many
        # existing status.set() calls to the page that owns the running task.
        self.prog_box = ttk.Frame(main, style="App.TFrame")
        self.prog_box.pack(fill="x", after=top)
        srow = ttk.Frame(self.prog_box, style="App.TFrame")
        srow.pack(fill="x", side="bottom")
        self._srow = srow
        self.pct_lbl = ttk.Label(srow, text="", style="Pct.TLabel", width=5, anchor="e")
        self.pct_lbl.pack(side="right")
        self.status_lbl = ttk.Label(srow, text="", style="Muted.TLabel")
        self.status_lbl.pack(side="left")
        # The shared log stays folded away behind this link; errors unfold it (see log()).
        self._log_open = False
        self.details_lbl = ttk.Label(srow, text="Show details", style="Link.TLabel", cursor="hand2")
        self.details_lbl.bind("<Button-1>", lambda _e: self._set_log_open(not self._log_open))
        self._page_progress = {}            # page title -> PageProgress
        self._task_owner = None             # page title whose task is running
        self._shown_progress = None
        self.status = _StatusRouter(self)
        self._show_page_progress()

        # Log
        logwrap = tk.Frame(main, highlightthickness=1, bd=0)      # shown by _place_log
        self.logwrap = logwrap
        self._cards.append(logwrap)
        self.log_box = tk.Text(logwrap, height=6, state="disabled", wrap="word", relief="flat",
                               bd=0, highlightthickness=0, padx=px(CARD_RADIUS), pady=px(10),
                               font=("Consolas", 9))
        sb3 = ttk.Scrollbar(logwrap, orient="vertical", command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=sb3.set)
        sb3.pack(side="right", fill="y")
        self.log_box.pack(side="left", fill="both", expand=True)

        self.apply_theme(self.theme)
        if self.settings.get("sidebar_compact"):
            self.set_sidebar(True, animate=False)
        self.after(300, self._hover_tick)
        self.after(3000, self._prewarm_other_theme)  # so the first theme switch is instant too
        self.after(4500, self._prepare_dim_logos)    # greyed sidebar logo, ready before it is needed
        self._drag_widgets = (self.side, side, brand, self.logo_lbl, self.tagline, main, title_row,
                              self.title_icon, self.page_title, self.page_sub)
        if sys.platform == "win32":
            self.after(60, self.go_borderless)
        self._place_log()
        self._drv_set("new")
        self._intel_refresh()
        self._inst_sync_toggle()

    # ---- Drivers page: status card and list states ---------------------------
    def _drv_set(self, state, **info):
        """Put the Drivers page in a state: new (not scanned), scanning, updates, ok (up to
        date), error or installing. The status card and the list follow it."""
        d = self._drv
        if state in ("scanning", "installing") and d["state"] not in ("scanning", "installing"):
            d["prev"] = d["state"]
        d.update(info, state=state)
        lst = self.drv_list
        if state == "new":
            lst.set_empty("search", "No scan yet",
                          "Press Scan now to check Windows Update for newer drivers.")
        elif state == "scanning":
            lst.set_loading()
        elif state == "ok":
            lst.set_empty("check", "Nothing to update",
                          "Windows Update has no newer drivers for this PC. Graphics card makers "
                          "(NVIDIA, AMD, Intel) sometimes publish newer ones on their own sites.")
        elif state == "error":
            lst.set_empty("alert", "The update search didn't finish",
                          "The details below say what went wrong. Fix that, then press Try again.")
        self._drv_render()

    def _drv_render(self):
        """Redraw the status card for the current state (also once a minute, for 'ago')."""
        c = getattr(self, "c", None)
        if not c:
            return
        d, px = self._drv, self.px
        state, n = d["state"], d["n"]
        ago = dash_ago(d["at"])
        if state == "new":
            look = ("search", c["accent"], "Check your drivers",
                    "Takes a minute or two. Nothing is installed unless you choose it.")
            scan = ("Scan now", "Accent.TButton")
        elif state == "scanning":
            look = ("spin", c["accent"], "Scanning for driver updates…",
                    "Reading your installed drivers and asking Windows Update.")
            scan = ("Scanning…", "TButton")
        elif state == "updates":
            look = ("download", c["warn"], f"{n} driver update{'s' if n != 1 else ''} available",
                    f"Last scanned {ago} · from Windows Update")
            scan = ("Rescan", "TButton")
        elif state == "ok":
            look = ("check", c["good"], "Your drivers are up to date",
                    f"Checked {ago} · {d['installed']} drivers installed")
            scan = ("Rescan", "TButton")
        elif state == "error":
            look = ("alert", c["bad"], "Couldn't check for driver updates",
                    "Windows Update didn't give an answer. The details below say why.")
            scan = ("Try again", "Accent.TButton")
        else:                                                    # installing
            k = d.get("k", 0)
            look = ("spin", c["accent"], f"Installing {k} driver{'s' if k != 1 else ''}…",
                    "Don't shut down the PC. The screen may flicker while drivers change.")
            scan = ("Rescan", "TButton")
        kind, col, title, sub = look
        self.hero_icon.show(kind, col, c["surface"])
        self.hero_title.configure(text=title)
        self.hero_sub.configure(text=sub)
        self.btn_scan.configure(text=scan[0], style=scan[1])
        want_install = state in ("updates", "installing")
        if want_install != bool(self.btn_install.winfo_manager()) or not self.btn_scan.winfo_manager():
            self.btn_install.pack_forget()
            self.btn_scan.pack_forget()
            if want_install:
                self.btn_install.pack(side="right")
            self.btn_scan.pack(side="right", padx=(0, px(10) if want_install else 0))
        self._refresh_install_btn()
        if self._drv_job is not None:
            self.after_cancel(self._drv_job)
        self._drv_job = self.after(60000, self._drv_render) if state in ("updates", "ok") else None

    def _drv_rows(self):
        """The list's rows for the current updates, with any failure from the last install."""
        rows = []
        for iid, u in self.updates.items():
            name, detail, date, size = driver_row(u)
            rows.append({"iid": iid, "name": name, "detail": detail, "date": date, "size": size,
                         "kind": driver_kind(u.get("klass"))})
        return rows

    def _intel_badge(self, text, kind=None):
        """Short Intel Wi-Fi status after the tab's name (it used to be a summary card)."""
        self.seg_tabs.set_count(2, text, kind)

    # ---- Drivers page: Installed tab ---------------------------------------------
    def _inst_search(self):
        if self.inst_query.get():
            self.inst_hint.place_forget()
        else:
            self.inst_hint.place(in_=self.inst_entry, x=0, rely=0.5, anchor="w")
        self.inst_list.set_query(self.inst_query.get())
        self._inst_sync_toggle()

    def _inst_toggle_all(self):
        if self.inst_query.get():               # a search shows every match open already
            return
        self.inst_list.set_all_open(not self.inst_list.all_open())
        self._inst_sync_toggle()

    def _inst_sync_toggle(self):
        searching = bool(self.inst_query.get())
        self.inst_toggle.configure(text="" if searching or not self.inst_list.items else
                                   "Collapse all" if self.inst_list.all_open() else "Expand all")

    def _inst_colors(self, c):
        field = blend(c["surface"], c["text"], 0.05)
        self.inst_box.configure(bg=field, highlightbackground=c["border"], highlightcolor=c["accent"])
        self.inst_entry.configure(bg=field, fg=c["text"], insertbackground=c["text"],
                                  disabledbackground=field)
        self.inst_hint.configure(bg=field, fg=c["muted"])
        m = self.inst_mag
        m.configure(bg=field)
        m.delete("all")
        draw_status_glyph(m, "search", self.px(18), self.px(16), c["muted"],
                          lambda n: self.px(n) * 0.8)
        self.inst_list.set_colors(c)
        self._inst_search()

    # ---- Drivers page: Intel Wi-Fi tab -------------------------------------------
    def _intel_toggle_manual(self):
        self._intel_manual_open = not self._intel_manual_open
        self._intel_refresh()

    def _intel_refresh(self):
        """Redraw the Intel Wi-Fi summary from what the last scan (or a typed version) found."""
        ad = self.intel_adapters or []
        latest = self._intel_latest                          # (version, typed by hand?) or None
        if not self._intel_scanned:
            data = {"title": "Intel Wi-Fi",
                    "sub": "Scan your drivers to compare your Intel Wi-Fi driver with Intel's latest.",
                    "pill": None, "boxes": [("Installed driver", "–", "Not scanned yet"),
                                            ("Latest from Intel", "–", "")]}
        elif not ad:
            data = {"title": "No Intel Wi-Fi adapter found",
                    "sub": "This PC has no Intel Wi-Fi adapter, so there is nothing to compare.",
                    "pill": None, "boxes": None}
        else:
            a = ad[0]
            more = f" · and {len(ad) - 1} more" if len(ad) > 1 else ""
            hot = False
            if latest is None:
                pill, lv, note = ("Check Intel's site", None), "Unknown", "Intel's page couldn't be read"
            else:
                lv = latest[0]
                note = "As you typed it from Intel's page" if latest[1] else "From Intel's download page"
                hot = any(version_tuple(x.get("DriverVersion")) < version_tuple(lv) for x in ad)
                pill = ("Update available", "warn") if hot else ("Up to date", "good")
            data = {"title": a.get("DeviceName") or "Intel Wi-Fi adapter", "sub": "Intel Wi-Fi adapter" + more,
                    "pill": pill, "hot": hot,
                    "boxes": [("Installed driver", a.get("DriverVersion") or "?",
                               short_date(a.get("DriverDate")) or "No date"),
                              ("Latest from Intel", lv, note)]}
        self.intel_card.show(data)
        needed = bool(ad) and (latest is None or latest[1])      # no automatic answer: always shown
        show_manual = needed or (bool(ad) and self._intel_manual_open)
        if show_manual and not self.intel_manual_frame.winfo_manager():
            self.intel_manual_frame.grid(row=4, column=0, sticky="w", pady=(self.px(12), 0))
        elif not show_manual:
            self.intel_manual_frame.grid_remove()
        if ad and not needed:
            self.intel_manual_link.grid()
        else:
            self.intel_manual_link.grid_remove()

    # ---- the shared log, folded behind 'Show details' ---------------------------
    FOLDED_LOG_PAGES = ("Drivers",)                  # log behind 'Show details'
    OPEN_LOG_PAGES = ("Shutdown Scheduler",)          # no status row for the link: log always shown

    def _set_log_open(self, flag):
        self._log_open = bool(flag)
        self._place_log()

    def _place_log(self):
        """Show the 'Show details' link on pages that log, and the log itself when unfolded."""
        lw, link = getattr(self, "logwrap", None), getattr(self, "details_lbl", None)
        if lw is None or link is None:
            return
        page = self._current_page()
        folded = page in self.FOLDED_LOG_PAGES
        link.configure(text="Hide details" if self._log_open else "Show details")
        if folded and not link.winfo_manager():
            link.pack(side="left", padx=(self.px(12), 0))
        elif not folded:
            link.pack_forget()
        if page in self.OPEN_LOG_PAGES or (folded and self._log_open):
            if not lw.winfo_manager():
                lw.pack(fill="x", pady=(self.px(8), 0))
        else:
            lw.pack_forget()

    # ---- page switch animation ----------------------------------------------
    # The page being left fades and glides away over the new one (see CoverFade).
    PAGE_PUSH_S = 0.22          # seconds for one switch (after the new page has painted)
    PAGE_GLIDE = 26             # how far the old page glides (px at 100 %)

    def _page_push_prepare(self, tab_id):
        """Called just before the page notebook switches pages: covers the page with its
        picture, and returns what starts the fade once the new page is in. None (switch
        instantly) when animations are off in Windows or no picture can be had."""
        self._orb_fade.finish()                       # a scan screen fading on the old page
        fade = self._page_fade
        fade.finish()                                 # a switch still running: land it first
        try:
            cur = self.top_nb.select()
            if not cur:
                return None
            old, new = self.top_nb.index(cur), self.top_nb.index(tab_id)
        except tk.TclError:
            return None
        if old == new or not fade.cover(self._main, keep_clear=self.side):
            return None
        return lambda: fade.reveal(1 if new > old else -1, self.PAGE_PUSH_S, self.PAGE_GLIDE)

    def _page_push_finish(self):
        """End a running page switch at once."""
        self._page_fade.finish()

    # ---- theming ----------------------------------------------------------
    def _on_nav_change(self, _event=None):
        """Keep the page heading in step with the selected sidebar item."""
        try:
            title = self.top_nb.tab(self.top_nb.select(), "text")
        except tk.TclError:
            return
        self.page_title.configure(
            text=f"Welcome back, {windows_display_name()}" if title == "Dashboard" else title)
        self._update_title_icon()
        self._show_page_progress()
        self._place_log()                       # does nothing until the log is built
        sub = {"Drivers": "Scan, review and update drivers. You choose what gets installed.",
               "Cleanup": "Free up disk space: clean temp files and caches now, or scan deeper for clutter.",
               "Uninstaller": "Remove programs you no longer need.",
               "Programs": "Keep your apps up to date with Windows Package Manager.",
               "Python": "Every Python on this PC, compared with the newest release of its series.",
               ".NET": "Installed .NET runtimes and SDKs, compared with Microsoft's latest releases.",
               "VC++": "Visual C++ Redistributable packages, compared with the latest supported versions.",
               "Startup Apps": "Check the apps that start with Windows and choose which ones may.",
               "Shutdown Scheduler": "Turn your PC off automatically at a time you choose.",
               "Monitor": "Live view of your PC: specs, CPU, memory, drives and the busiest programs.",
               "Dashboard": "Here's how your PC is doing.",
               "Settings": "Appearance, PC alerts and app updates."
               }.get(title, "")
        if title in ("Dashboard", "Welcome"):   # their own headings carry the greeting instead
            self.title_row.pack_forget()
            self.page_sub.pack_forget()
        else:                                   # the grey line first, the bold title under it
            if not self.title_row.winfo_manager():
                self.title_row.pack(anchor="w", pady=(self.px(2), self.px(14)), before=self.top_nb)
            if sub:
                self.page_sub.configure(text=sub)
                if not self.page_sub.winfo_manager():
                    self.page_sub.pack(anchor="w", pady=(self.px(8), 0), before=self.title_row)
            else:
                self.page_sub.pack_forget()
        self._place_drag_strips()               # the strip beside the title follows it
        welcome = getattr(self, "welcome", None)
        if welcome is not None:
            if title == "Welcome":
                welcome.on_show()
            elif welcome.shown:
                welcome.on_hide()

    # ---- sidebar greyed out while a Welcome card is chosen ------------------------------
    SIDE_DIM_TO = {"dark": "#15141b", "light": "#dedbe8"}

    def set_side_dim(self, amount):
        """Grey the sidebar panel out (amount 0..1). Repaints only on a visible change."""
        amount = max(0.0, min(1.0, amount))
        last = getattr(self, "_side_dim", 0.0)
        if amount == last or (abs(amount - last) < 0.02 and amount not in (0.0, 1.0)):
            return
        self._side_dim = amount
        if getattr(self, "c", None):
            self._paint_sidebar()

    def _paint_sidebar(self):
        c, s, d = self.c, self.style, self._side_dim
        base, grey = PALETTES[self.theme], self.SIDE_DIM_TO[self.theme]
        sb = c["sidebar"] = blend(base["side"], grey, 0.9 * d)
        c["sidebar2"] = blend(base["side2"], grey, 0.9 * d)
        c["side_fg"] = blend(base["side_fg"], blend(grey, "#ffffff", 0.42), d)
        c["side_hi"] = blend(base["side_hi"], blend(grey, base["side_fg"], 0.6), d)
        s.configure("Side.TFrame", background=sb)
        s.configure("SideFoot.TFrame", background=c["sidebar2"])
        s.configure("Title.TLabel", background=sb)
        s.configure("SideMuted.TLabel", background=sb, foreground=blend(sb, c["side_fg"], 0.85 - 0.2 * d))
        s.configure("SideGood.TLabel", background=sb)
        s.configure("SideWarn.TLabel", background=sb)
        self.side_nav.set_colors(c)
        self.foot_nav.set_colors(c)
        self.side_who.set_colors(c)
        self.hamburger.set_colors(c)
        if self.SIDE_RADIUS:
            round_card_corners(self.side_panel, c, self.px, flush=True, inner=sb, edge="", radius=self.SIDE_RADIUS,
                               inner_bottom=c["sidebar2"])
        tk.Misc.lift(self._edge)
        self._update_logo(c)
        if d > 0:
            self._prepare_dim_logos()

    def _prepare_dim_logos(self):
        """Greyed copies of the sidebar logo and emblem (four strengths), made once in the
        background from the PNGs themselves (Tk can't tint an image)."""
        scale = round(self._ui_scale, 2)
        if getattr(self, "_dim_logo_src", None) == scale:
            return
        self._dim_logo_src, self._dim_logo_data = scale, {}
        srcs = {"logo": LOGO_PNG["dark"][min(LOGO_PNG["dark"], key=lambda sc: abs(sc - self._ui_scale))],
                "emblem": EMBLEM_PNG[min(EMBLEM_PNG, key=lambda sc: abs(sc - self._ui_scale))]}

        def work():
            out = {}
            try:
                for kind, b64 in srcs.items():
                    dec = png_rgba_decode(base64.b64decode(b64))
                    if dec is None:
                        continue
                    w, h, pixels = dec
                    for lv in (1, 2, 3, 4):
                        out[(kind, lv)] = base64.b64encode(
                            png_rgba_encode(w, h, greyed_rgba(pixels, lv / 4))).decode("ascii")
            except Exception:
                out = {}
            if getattr(self, "_dim_logo_src", None) == scale:
                self._dim_logo_data = out               # one assignment: safe to hand over
        threading.Thread(target=work, daemon=True).start()

    def _dim_logo(self, kind):
        """The greyed logo for the sidebar's current dimming, or None (not dimmed / not made yet)."""
        lv = int(round(getattr(self, "_side_dim", 0.0) * 4))
        scale = round(self._ui_scale, 2)
        if not lv or getattr(self, "_dim_logo_src", None) != scale:
            return None
        data = getattr(self, "_dim_logo_data", {}).get((kind, lv))
        if not data:
            return None
        key = ("dim", kind, lv, scale)
        if key not in self._logo_cache:
            self._logo_cache[key] = tk.PhotoImage(master=self, data=data)
        return self._logo_cache[key]

    def _logo_image(self, theme):
        """Pre-rendered logo PNG closest to the current screen scaling (Tk can't resize smoothly)."""
        key = (theme, round(self._ui_scale, 2))
        if key not in self._logo_cache:
            table = LOGO_PNG[theme]
            best = min(table, key=lambda sc: abs(sc - self._ui_scale))
            self._logo_cache[key] = tk.PhotoImage(data=table[best])
        return self._logo_cache[key]

    def _emblem_image(self):
        key = ("emblem", round(self._ui_scale, 2))
        if key not in self._logo_cache:
            best = min(EMBLEM_PNG, key=lambda sc: abs(sc - self._ui_scale))
            self._logo_cache[key] = tk.PhotoImage(data=EMBLEM_PNG[best])
        return self._logo_cache[key]

    def _update_logo(self, c):
        self.logo_lbl.show(c, self._layout_compact, self._side_dim)

    # ---- borderless window ----------------------------------------------------
    def go_borderless(self, force=False):
        """Drop the Windows title bar so sidebar and page read as one seamless surface."""
        if self.frameless:
            return
        if not (force or make_borderless(self)):
            return
        self.frameless = True
        self.win_controls.place(relx=1.0, x=0, y=0, anchor="ne")
        tk.Misc.lift(self.win_controls)
        self.win_controls.set_colors(self.c)
        for _ in range(2):       # transparent glass pixels let clicks through, so use solid drag strips
            self._drag_strips.append(tk.Frame(self._shell, bd=0, highlightthickness=0))
        self._drag_widgets = tuple(self._drag_widgets) + tuple(self._drag_strips)
        self._shell.bind("<Configure>", lambda _e: self._place_drag_strips(), add="+")
        self.title_row.bind("<Configure>", lambda _e: self._place_drag_strips(), add="+")
        self._place_drag_strips()
        self._tint_drag_strips()
        for w in self._drag_widgets:
            w.bind("<ButtonPress-1>", self._drag_start, add="+")
            w.bind("<B1-Motion>", self._drag_move, add="+")
            w.bind("<Double-Button-1>", lambda _e: self.toggle_maximize(), add="+")
            w.bind("<<GlassDouble>>", lambda _e: self.toggle_maximize(), add="+")   # via GlassCatcher
        self._apply_glass()

    def _place_drag_strips(self):
        """Strip 1: the very top edge. Strip 2: the empty space right of the page title."""
        if not self._drag_strips:
            return
        px = self.px
        W = self._shell.winfo_width()
        ctl = self.win_controls.winfo_reqwidth()
        top = px(22)
        # from the page's left edge: over the sidebar it would hide the purple panel's rounded
        # top (its page-coloured margin drags the window itself)
        try:
            sx = int(self._main.place_info()["x"])
        except (KeyError, ValueError, tk.TclError):
            sx = int(self.side.cget("width")) + 1
        self._drag_strips[0].place(x=sx, y=0, width=max(1, W - ctl - sx), height=top)
        tr = self.title_row
        if tr.winfo_manager():
            x0 = tr.winfo_rootx() - self._shell.winfo_rootx() + tr.winfo_width()
            h = max(tr.winfo_height(), px(30))
            y0 = max(top, tr.winfo_rooty() - self._shell.winfo_rooty())
            self._drag_strips[1].place(x=x0, y=y0, width=max(1, W - ctl - x0), height=min(h, px(60)))
        else:                                    # no page title (Dashboard): nothing to sit beside
            self._drag_strips[1].place_forget()
        for st in self._drag_strips:
            tk.Misc.lift(st)
        tk.Misc.lift(self.win_controls)

    def _tint_drag_strips(self):
        c = getattr(self, "c", None)
        if not c or not self._drag_strips:
            return
        for st in self._drag_strips:                 # see-through on glass; GlassCatcher takes the clicks
            st.configure(bg=c["bg"])

    def _drag_start(self, e):
        """Let Windows move the window, exactly as if its own title bar were dragged.
        The title bar was removed behind Tk's back, so Tk's own 'wm geometry +x+y' still
        allows for a caption: each call resized the window and repainted every widget
        (~36 ms), so the window fell behind the cursor and left ghost trails. A native
        move just slides the finished picture (no repaint) and also gives Aero Snap and
        drag-to-restore from maximised. Falls back to a direct SetWindowPos move."""
        self._drag_off = None
        try:
            u = ctypes.windll.user32
            u.GetParent.restype = ctypes.c_void_p
            u.GetParent.argtypes = [ctypes.c_void_p]
            u.PostMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t]
            hwnd = u.GetParent(self.winfo_id())
            if hwnd:
                u.ReleaseCapture()
                # WM_NCLBUTTONDOWN on HTCAPTION. Posted, not sent: Windows' move loop must run
                # from Tk's own event loop, not nested inside this Python callback (a nested
                # loop re-enters Python while ctypes has released the GIL and aborts Python).
                if u.PostMessageW(hwnd, 0x00A1, 2, 0):
                    self.after(50, self.win_controls._draw)   # snapped/restored: refresh the max icon
                    return
        except Exception:
            pass
        try:                                    # offset from the outer frame (what SetWindowPos moves)
            r = (ctypes.c_long * 4)()
            ctypes.windll.user32.GetWindowRect(ctypes.c_void_p(ctypes.windll.user32.GetParent(self.winfo_id())), r)
            self._drag_off = (e.x_root - r[0], e.y_root - r[1])
        except Exception:
            self._drag_off = (e.x_root - self.winfo_x(), e.y_root - self.winfo_y())

    def _drag_move(self, e):
        """Fallback drag (only when the native move above was unavailable)."""
        if self.state() == "zoomed" or not getattr(self, "_drag_off", None):
            return
        try:
            u = ctypes.windll.user32
            u.SetWindowPos.argtypes = [ctypes.c_void_p, ctypes.c_void_p] + [ctypes.c_int] * 4 + [ctypes.c_uint]
            hwnd = u.GetParent(self.winfo_id())
            # NOSIZE | NOZORDER | NOACTIVATE: a pure move, no resize and no full repaint
            u.SetWindowPos(hwnd, None, e.x_root - self._drag_off[0], e.y_root - self._drag_off[1], 0, 0, 0x15)
        except Exception:
            self.geometry(f"+{e.x_root - self._drag_off[0]}+{e.y_root - self._drag_off[1]}")

    def minimize(self):
        try:
            self.iconify()
        except tk.TclError:
            pass

    def toggle_maximize(self):
        try:
            self.state("normal" if self.state() == "zoomed" else "zoomed")
        except tk.TclError:
            return
        self.after(50, self.win_controls._draw)

    # ---- activity history --------------------------------------------------
    def show_history(self):
        d = getattr(self, "_history_dlg", None)
        try:
            if d is not None and d.winfo_exists():
                d.fill()
                d.lift()
                d.focus_set()
                return
        except tk.TclError:
            pass
        self._history_dlg = HistoryDialog(self)

    def undo_on_page(self, u):
        """Undo kinds that go through an app page. Returns (ok, message)."""
        kind = u.get("type")
        if kind == "unskip":
            tab = next((t for t in self.pkg_tabs if t.label == u.get("page")), None)
            if tab is None:
                return False, "That page isn't there any more."
            tab._unskip([u.get("key")])
            return True, ""
        if kind == "power":
            st = self.shutdown_tab
            if not st.target or abs(st.target - float(u.get("at", 0))) > 2:
                return False, "That one isn't scheduled any more."
            st.cancel()
            return (st.target is None), ("" if st.target is None else "Windows didn't cancel it.")
        if kind == "restore":
            open_system_restore(self)
            return True, ""
        return False, "This change can't be undone from here."

    def after_undo(self, u):
        """Bring the page an undo touched up to date."""
        kind = u.get("type")
        if kind in ("startup", "delay") and self.startup.scanned and not self.busy:
            self.startup.start_scan(quiet=True)
        elif kind == "plan":
            self.dashboard._read_plan()

    # ---- the notification-area (tray) icon -------------------------------------
    def tray_wanted(self):
        return bool(dict(ALERT_DEFAULTS, **self.settings.get("alerts", {}))["tray"])

    def ensure_tray(self):
        """The tray icon, shown (created the first time)."""
        global _TRAY
        if getattr(self, "tray", None) is None:
            try:
                self.tray = _TRAY = TrayIcon(self, self.open_from_tray, self._tray_menu)
            except Exception as e:
                self.log(f"The notification-area icon couldn't be added: {e}")
                return None
        self.tray.show()
        return self.tray

    def sync_tray(self):
        """Show or remove the tray icon to match the setting."""
        if self.tray_wanted() or self.scheduled_run:
            self.ensure_tray()
        elif getattr(self, "tray", None) is not None:
            self.tray.hide()

    def open_from_tray(self):
        self.deiconify()
        if self.state() == "iconic":
            self.state("normal")
        self.lift()
        self.focus_force()
        if not self.tray_wanted() and getattr(self, "tray", None) is not None:
            self.tray.hide()

    def _tray_menu(self, cmd):
        if cmd == 1:
            self.open_from_tray()
        elif cmd == 2:
            self.open_from_tray()
            self.show_page(self.dashboard)
            self.dashboard.check_all()
        elif cmd == 3:
            self.close_app()

    def _on_unmap(self, e):
        """Minimised with the tray setting on: leave the taskbar, wait in the tray."""
        if e.widget is self and self.tray_wanted() and self.state() == "iconic":
            self.after(0, lambda: self.ensure_tray() and self.state() == "iconic" and self.withdraw())

    def close_app(self):
        if self.busy and self._task_critical and not messagebox.askyesno(
                "Still working",
                "Something is still being installed, updated, cleaned or removed. Closing now can "
                "leave it half finished.\n\nClose anyway?", icon="warning", default="no", parent=self):
            return
        global _TRAY
        if getattr(self, "tray", None) is not None:
            self.tray.stop()
            self.tray = _TRAY = None
        _PillDiskCache.save()
        self.destroy()

    # ---- collapsible sidebar ------------------------------------------------
    def toggle_sidebar(self):
        """Hamburger: pin the sidebar open or collapsed (remembered between runs)."""
        if self._hover_open:                # open only because of the pointer: make it permanent
            self._end_overlay(keep_expanded=True)
            self.settings["sidebar_compact"] = False
        else:
            self.set_sidebar(not self.sidebar_compact, animate=True)
            self.settings["sidebar_compact"] = self.sidebar_compact
            if self.sidebar_compact:
                # The pointer is still on the rail after clicking the menu button: don't let
                # hover-to-open reopen it until the pointer has left the sidebar once.
                self._hover_blocked = True
        save_settings(self.settings)

    def _layout_sidebar(self, compact):
        """Switch the sidebar contents between icons-only and full (width is handled separately)."""
        px = self.px
        self._layout_compact = compact
        for nav in (self.side_nav, self.foot_nav, self.side_who):
            nav.set_compact(compact)
        self._fit_tagline()
        # same left edge in both modes, so the logo, menu button and dot never shift sideways
        # top padding clears the panel's rounded corner, so the logo is never painted over
        self.brand.configure(padding=(px(14), px(28), px(12), px(10 if compact else 18)))
        self.logo_lbl.pack_configure(anchor="w")
        self.hamburger.pack_configure(anchor="w", pady=(px(10 if compact else 12), 0))
        if getattr(self, "c", None):
            self._update_logo(self.c)

    SHORT_SIDEBAR = 700            # logical px: below this the tagline gives its room to the list
    SIDE_MARGIN = 0                # logical px of page colour around the sidebar panel (0: flush)
    SIDE_RADIUS = 0                # its corner radius (0: square, with a hairline on its right edge)

    def _fit_tagline(self, _e=None):
        """Show the tagline under the logo only in the full sidebar on a window tall enough;
        on a short window its line goes to the page list so every item stays visible."""
        h = self.side.winfo_height()
        want = not getattr(self, "_layout_compact", False) and (h <= 1 or h >= self.px(self.SHORT_SIDEBAR))
        if want and not self.tagline.winfo_manager():
            self.tagline.pack(anchor="w", pady=(self.px(2), 0), before=self.hamburger)
        elif not want and self.tagline.winfo_manager():
            self.tagline.pack_forget()

    def _set_side_width(self, w, page_for=None):
        """Sidebar width w; the page starts right after it. page_for: the sidebar width the
        page is laid out for (during a slide: the final width, so the page only moves)."""
        w = max(1, int(w))
        self.side.configure(width=w)
        pw = w if page_for is None else max(1, int(page_for))
        self._main.place_configure(x=w + 1, width=-(pw + 1))
        self._place_drag_strips()                 # the top strip starts where the page starts

    def _anim_width(self, target, done=None, duration=0.26, page_for=None):
        """Smooth, time-based ease-out of the sidebar width (same speed on any PC).
        page_for: keep the page laid out for this sidebar width (it is only moved, never
        resized): the hover peek, where re-laying out the whole page froze the slide."""
        if self._side_anim:
            self.after_cancel(self._side_anim)
            self._side_anim = None
        try:                                        # where the page edge really is (mid-slide too)
            start = int(self._main.place_info()["x"]) - 1
        except (KeyError, ValueError, tk.TclError):
            start = int(self.side.winfo_width() or self.side.cget("width"))
        if start == target or duration <= 0:
            self._set_side_width(target, page_for=page_for)
            self._hires_timer(False)
            if done:
                done()
            return
        self._hires_timer(True)
        # Only the page moves during the slide. The sidebar is resized once, never per frame
        # (each sidebar resize re-lays out and repaints it, ~11 ms): when opening it goes to
        # full width up front, hidden under the page, which then slides right to reveal it;
        # when closing, the page slides left over it and the sidebar shrinks at the end.
        # The page is laid out once at its final width *before* the clock starts, so that
        # one-off relayout (25-40 ms) can't eat into the motion and make the first step jump.
        if target > start:
            self.side.configure(width=target)
        self._main.place_configure(x=start + 1, width=-((target if page_for is None else page_for) + 1))
        self.update_idletasks()
        clock = {}
        gen = self._side_gen = getattr(self, "_side_gen", 0) + 1
        vsync = self._dwm_flush() is not None

        def tick():
            if gen != self._side_gen:               # a newer slide took over
                return
            began = time.perf_counter()
            # The clock starts at the first frame, after Windows has painted that relayout
            # (painting happens in the event loop, so it would otherwise eat into the motion).
            t0 = clock.setdefault("t0", began)
            t = min(1.0, (began - t0) / duration)
            e = self._slide_ease(t)
            if t >= 1.0:                            # final, consistent sidebar + page geometry
                self._set_side_width(target, page_for=page_for)
            else:
                self._main.place_configure(x=int(round(start + (target - start) * e)) + 1)
            if t < 1.0:
                self._paint_now()                   # this frame, uncovered sidebar strip included
                if gen != self._side_gen:
                    return
                if vsync:
                    # Hand the frame to the screen and wait for its next refresh, so every
                    # refresh shows exactly one new step (a 16 ms timer drifts against the
                    # display and now and then shows two steps at once, or none: judder).
                    flush = self._dwm_flush()
                    if flush is not None:
                        flush()
                    self._side_anim = self.after(0, tick)
                else:
                    spent = (time.perf_counter() - began) * 1000
                    self._side_anim = self.after(max(1, int(self.FRAME_MS - spent)), tick)
            else:
                self._side_anim = None
                self._hires_timer(False)
                if done:
                    done()
        self._side_anim = self.after(1, tick)       # first frame once the relayout is on screen

    @staticmethod
    def _slide_ease(t, x1=0.2, y1=0.0, x2=0.0, y2=1.0):
        """Sidebar slide curve, the cubic Bezier (0.2, 0, 0, 1): it gets going without a
        jump on the first frame, moves most of the way quickly and lands softly."""
        t = max(0.0, min(1.0, t))
        if t in (0.0, 1.0):
            return t

        def bez(u, a, b):
            return 3 * a * u * (1 - u) ** 2 + 3 * b * u * u * (1 - u) + u ** 3
        lo, hi = 0.0, 1.0                           # solve x(u) = t (x rises steadily)
        for _ in range(24):
            mid = (lo + hi) / 2
            if bez(mid, x1, x2) < t:
                lo = mid
            else:
                hi = mid
        return bez((lo + hi) / 2, y1, y2)

    def _paint_now(self):
        """Lay out and paint everything pending right now: the idle redraws, and the
        repaints Windows asks for where the page just uncovered the sidebar (those come
        as window events, which would otherwise only be handled a frame later). The
        window-drag strips along the top move with the page, so they never cover the
        sidebar's top mid-slide."""
        self.update_idletasks()
        self._place_drag_strips()
        try:
            flags = 4 | 2                           # TCL_WINDOW_EVENTS | TCL_DONT_WAIT
            for _ in range(64):
                if not self.tk.dooneevent(flags):
                    break
        except (tk.TclError, AttributeError):
            pass
        self.update_idletasks()

    _dwm_fn, _dwm_looked = None, False

    @classmethod
    def _dwm_flush(cls):
        """DwmFlush (waits for the desktop's next composed frame), or None."""
        if not cls._dwm_looked:
            cls._dwm_looked = True
            try:
                fn = ctypes.windll.dwmapi.DwmFlush
                fn.restype = ctypes.c_long
                cls._dwm_fn = fn
            except Exception:
                cls._dwm_fn = None
        return cls._dwm_fn

    FRAME_MS = 16

    def _hires_timer(self, on):
        """1 ms Windows timer precision while an animation runs (the default ~15.6 ms steps
        make Tk's after() frames uneven), restored as soon as it ends."""
        if on == getattr(self, "_hires_on", False) or (not on and getattr(self, "_hires_keep", False)):
            return
        try:
            winmm = ctypes.windll.winmm
            (winmm.timeBeginPeriod if on else winmm.timeEndPeriod)(1)
            self._hires_on = on
        except Exception:
            pass

    def set_sidebar(self, compact, animate=True):
        """Pin the sidebar: icons-only rail (compact=True) or the full sidebar."""
        if self._hover_open:
            self._end_overlay(keep_expanded=not compact)
            if not compact:
                return
        target = self.px(72) if compact else self.px(252)
        self.sidebar_compact = compact
        if compact:                          # text slides away with the width, then switch to icons-only
            if animate:
                self._anim_width(target, done=lambda: self._layout_sidebar(True))
            else:
                self._anim_width(target, duration=0)
                self._layout_sidebar(True)
        else:
            self._layout_sidebar(False)
            self._anim_width(target, duration=0.26 if animate else 0)

    # ---- hover-to-open: the collapsed rail slides open over the page while the pointer is on it ----
    def _pointer_in_sidebar(self):
        """True while the pointer is in (or just beside) the sidebar column. Pure geometry: it does
        not matter whether the pixel under the pointer is an icon, a gap or see-through glass."""
        try:
            x, y = self.winfo_pointerxy()
            rx, ry = self.side.winfo_rootx(), self.side.winfo_rooty()
            if self._hover_open:                      # once open, stay open a bit beyond the edge
                w, margin = self.px(252), self.px(36)
            else:                                     # open from anywhere along the rail
                w, margin = self.px(72), self.px(10)
            return (rx - 2 <= x < rx + w + margin and
                    ry - self.px(40) <= y < ry + self.side.winfo_height() + self.px(40))
        except tk.TclError:
            return False

    HOVER_OPEN_S, HOVER_CLOSE_S = 0.06, 0.35   # pointer on the rail / away, before it opens / closes

    def _hover_tick(self):
        """Watch the pointer for hover-to-open. Every 16 ms while the sidebar is collapsed (so
        it reacts at once), otherwise every 40 ms. Times are measured, not counted in ticks."""
        now = time.perf_counter()
        try:
            inside = self._pointer_in_sidebar()
            if getattr(self, "_hover_blocked", False) and not inside:
                self._hover_blocked = False         # pointer left after a menu-button collapse
            if self.sidebar_compact and not self._hover_open:
                blocked = getattr(self, "_hover_blocked", False) or self._side_anim is not None
                if not (inside and not blocked):
                    self._hover_in = 0
                elif not self._hover_in:
                    self._hover_in = now            # when the pointer arrived
                elif now - self._hover_in >= self.HOVER_OPEN_S and not self.busy_dialog:
                    self._begin_overlay()
            elif self._hover_open:
                if inside:
                    self._hover_out = 0
                elif not self._hover_out:
                    self._hover_out = now           # when the pointer left
                elif now - self._hover_out >= self.HOVER_CLOSE_S:
                    self._hover_out = 0
                    self._close_overlay()
        except Exception:
            pass
        if self.catcher is not None and now - getattr(self, "_catcher_at", 0.0) >= 0.035:
            self._catcher_at = now              # follow moves, resizes, minimise and stacking
            self.catcher.sync()
        self.after(16 if (self.sidebar_compact or self._hover_open) else 40, self._hover_tick)

    def _begin_overlay(self):
        """Slide the sidebar open. The page is pushed to the right as it grows, but keeps the
        layout it has for the collapsed rail: moving it is cheap, re-laying it out is not."""
        if self._hover_open:
            return
        self._hover_open, self._hover_out, self._hover_in = True, 0, 0
        self._layout_sidebar(False)          # sidebar_compact stays True: the pin setting is unchanged
        self._anim_width(self.px(252), page_for=self.px(72))

    def _close_overlay(self):
        if not self._hover_open:
            return

        def finish():
            if self._hover_open:
                self._end_overlay(keep_expanded=False)
        self._anim_width(self.px(72), done=finish, duration=0.22, page_for=self.px(72))

    def _end_overlay(self, keep_expanded):
        """Put the sidebar back into the normal layout (collapsed rail, or pinned open)."""
        self._side_gen = getattr(self, "_side_gen", 0) + 1     # a slide still running stops
        if self._side_anim:
            self.after_cancel(self._side_anim)
            self._side_anim = None
        self._hires_timer(False)
        w = self.px(252) if keep_expanded else self.px(72)
        self._hover_open = False
        self._set_side_width(w)
        self._layout_sidebar(not keep_expanded)
        self.sidebar_compact = not keep_expanded

    def _update_title_icon(self):
        c = getattr(self, "c", None)
        if c:
            self.title_icon.show(self._current_page() if hasattr(self, "prog_box") else
                                 self.page_title.cget("text"), c["accent"], c["bg"])

    def _top_page(self, widget):
        """The sidebar page a widget belongs to (itself, or the page it sits inside)."""
        w = widget
        while w is not None and getattr(w, "master", None) is not self.top_nb:
            w = getattr(w, "master", None)
        return w if w is not None else widget

    def show_page(self, widget):
        """Open the page a widget belongs to; for a Cleanup section, open that section too."""
        try:
            self.top_nb.select(self._top_page(widget))
        except tk.TclError:
            return
        if widget in (self.cleaner, self.junk):
            self.cleanup.show(widget)

    # ---- keyboard shortcuts --------------------------------------------------------
    def _key_page(self, i):
        tabs = self.top_nb.tabs()
        if i < len(tabs) and not isinstance(self.focus_get(), tk.Entry):
            self.top_nb.select(tabs[i])
        return "break"

    def _key_page_step(self, step):
        tabs = self.top_nb.tabs()
        if tabs:
            self.top_nb.select(tabs[(self.top_nb.index("current") + step) % len(tabs)])
        return "break"

    def _visible_in_page(self, cls):
        """Widgets of a class shown on the open page (the first found first)."""
        try:
            page = self.nametowidget(self.top_nb.select())
        except (tk.TclError, KeyError):
            return []
        out, todo = [], [page]
        while todo:
            w = todo.pop(0)
            if isinstance(w, cls) and w.winfo_ismapped():
                out.append(w)
            todo += w.winfo_children()
        return out

    def _key_scan(self):
        """F5: start the open page's scan (its orb), or scan again from its results."""
        if self.busy:
            return "break"
        for orb in self._visible_in_page(ScanOrb):
            if orb.mode == "idle":
                orb.start()
                return "break"
        for panel in self._visible_in_page(ResultsPanel):
            if not panel.src.rp_busy():
                panel.src.rp_rescan()
                return "break"
        return "break"

    def _key_search(self):
        """Ctrl+F: the open page's search box."""
        for panel in self._visible_in_page(ResultsPanel):
            if panel.head.focus_search():
                break
        return "break"

    def set_nav_badge(self, where, text, kind="warn"):
        """Small status pill on a sidebar item. where: a page widget (or a section inside a
        page, like Deep scan inside Cleanup) or the page's index."""
        try:
            idx = where if isinstance(where, int) else self.top_nb.index(self._top_page(where))
        except tk.TclError:
            return
        self.side_nav.set_badge(idx, text, kind)

    def toggle_theme(self):
        self.set_theme("light" if self.theme == "dark" else "dark")

    def set_theme(self, name):
        self.apply_theme(name)
        self.settings["theme"] = name
        save_settings(self.settings)
        self.after(1500, self._prewarm_other_theme)  # the theme just left, if anything is missing

    PREWARM_GAP_MS = 30            # pause between pictures, so the app stays responsive

    def _prewarm_other_theme(self):
        """Render the other theme's pill pictures quietly, one at a time with short pauses,
        so the first switch to it only shows cached pictures. Stops if the theme changes."""
        other_name = "light" if self.theme == "dark" else "dark"
        other = dict(PALETTES[other_name])
        other["sidebar"] = other["side"]               # as apply_theme builds it
        other["sidebar2"] = other["side2"]
        st = getattr(self, "settings_tab", None)
        styles = ({getattr(st, "btn_" + n): s for n, s in st.theme_button_styles(other_name).items()}
                  if st is not None else {})
        jobs = [lambda b=b, k=k: b._render(k)
                for b, k in GradientButton.prewarm_jobs(self.c, other, styles)]
        theme = self.theme
        self._prewarm_stats = {"theme": other_name, "jobs": len(jobs), "done": 0}

        def step():
            if self.theme != theme or not jobs:       # switched meanwhile, or finished
                return
            try:
                jobs.pop(0)()
                self._prewarm_stats["done"] += 1
            except tk.TclError:                        # that button went away: skip it
                pass
            self.after(self.PREWARM_GAP_MS, step)
        self.after(self.PREWARM_GAP_MS, step)

    def _glass_wanted(self):
        return self.glass_ok and self.settings["blur"] > 0 and not self.glass_failed

    def set_blur(self, value):
        """Settings slider: 0 = off, 1..100 = frosted glass strength."""
        was_on = self.glass_on
        self.settings["blur"] = int(value)
        self.glass_failed = False
        save_settings(self.settings)
        if self._glass_wanted() != was_on:
            self.apply_theme(self.theme)        # background colours change when glass turns on/off
        else:
            self._apply_glass()                 # only the tint opacity changes
            self.settings_tab.refresh()

    def _apply_glass(self):
        """Switch the see-through window on/off. Background pixels painted in the colour key are
        transparent, so the acrylic blur shows through them; cards and text areas stay solid."""
        ok = False
        if self._glass_wanted():
            try:
                self.attributes("-transparentcolor", self.c["bg"])
                ok = set_window_blur(self, True, PALETTES[self.theme]["bg"],
                                     blur_alpha(self.settings["blur"]))
            except Exception:
                ok = False
            if ok:
                try:                            # see-through pixels must still take the mouse
                    if self.catcher is None:
                        self.catcher = GlassCatcher(self)
                    else:
                        self.catcher.sync()
                except Exception:
                    ok = False
            if not ok:                          # roll back to a normal solid window
                self.glass_failed = True
                try:
                    self.attributes("-transparentcolor", "")
                except Exception:
                    pass
                set_window_blur(self, False, "#000000", 255)
        else:
            try:
                self.attributes("-transparentcolor", "")
            except Exception:
                pass
            if self.glass_ok:
                set_window_blur(self, False, "#000000", 255)
        self.glass_on = ok
        if not ok and self.catcher is not None:
            self.catcher.destroy()
            self.catcher = None

    def _style_scrollbars(self, c):
        """Windows 11 style scrollbar: no arrows, a slim rounded thumb that widens
        and darkens on hover/drag. The thumb is a 9-slice image element; its
        images are created once and repainted in place when the theme changes."""
        px, s = self.px, self.style
        w = px(12)                                   # track width
        end = w // 2                                 # rounded end (never stretched)
        cap = 2 * end + 4                            # + a 4px straight middle that stretches
        bg = c["surface"]
        if not hasattr(self, "_sb_imgs"):
            self._sb_imgs = {k: tk.PhotoImage(master=self, width=w, height=cap)
                             for k in ("rest", "hover", "press")}
            s.element_create("Modern.Vertical.Scrollbar.thumb", "image", self._sb_imgs["rest"],
                             ("pressed", self._sb_imgs["press"]),
                             ("active", self._sb_imgs["hover"]),
                             border=(0, end, 0, end), sticky="nsew")
            typing.cast(typing.Any, s).layout("Vertical.TScrollbar", [
                ("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
                    ("Modern.Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
        paint_capsule(self._sb_imgs["rest"], max(3, px(6)), blend(bg, c["muted"], 0.6), bg)
        paint_capsule(self._sb_imgs["hover"], max(4, px(8)), blend(bg, c["muted"], 0.85), bg)
        paint_capsule(self._sb_imgs["press"], max(4, px(8)), blend(bg, c["text"], 0.75), bg)
        s.configure("Vertical.TScrollbar", troughcolor=bg, background=bg, bordercolor=bg,
                    lightcolor=bg, darkcolor=bg, gripcount=0, relief="flat", borderwidth=0,
                    troughrelief="flat", width=w)

    def apply_theme(self, name):
        self.theme = name
        c = self.c = dict(PALETTES[name])
        c["sidebar"] = c["side"]                # the purple sidebar panel (SideOuter = its margin)
        c["sidebar2"] = c["side2"]              # ...fading to neon pink at its bottom
        c["side_hi"] = c["side_hi"]             # the open page's name (dimmed by _paint_sidebar)
        s, px = self.style, self.px
        self.configure(bg=c["bg"])

        s.configure(".", font=(FONT, 10), background=c["bg"], foreground=c["text"],
                    bordercolor=c["border"], focuscolor=c["bg"])
        s.configure("App.TFrame", background=c["bg"])
        s.configure("Card.TFrame", background=c["surface"])
        s.configure("Side.TFrame", background=c["sidebar"])
        s.configure("SideFoot.TFrame", background=c["sidebar2"])
        s.configure("SideOuter.TFrame", background=c["bg"])
        s.configure("Divider.TFrame", background=c["border"])

        s.configure("TLabel", background=c["bg"], foreground=c["text"])
        s.configure("Title.TLabel", font=(HEAD, 16, "bold"), background=c["sidebar"])
        s.configure("Page.TLabel", font=(HEAD, 20, "bold"))
        s.configure("SideMuted.TLabel", background=c["sidebar"], foreground=blend(c["sidebar"], c["side_fg"], 0.85),
                    font=(FONT, 9))
        s.configure("SideGood.TLabel", background=c["sidebar"], foreground=c["good"],
                    font=(FONT, 9, "bold"))
        s.configure("SideWarn.TLabel", background=c["sidebar"], foreground=c["warn"],
                    font=(FONT, 9, "bold"))
        s.configure("Muted.TLabel", foreground=c["muted"])
        s.configure("Good.TLabel", foreground=c["good"], font=(FONT, 9, "bold"))
        s.configure("Warn.TLabel", foreground=c["warn"], font=(FONT, 9, "bold"))
        for name_, fg, font in [
            ("CardCap", c["muted"], (HEAD, 8, "bold")),
            ("CardVal", c["text"], (HEAD, 24, "bold")),
            ("CardValGood", c["good"], (HEAD, 24, "bold")),
            ("CardValWarn", c["warn"], (HEAD, 24, "bold")),
            ("CardValBad", c["bad"], (HEAD, 24, "bold")),
            ("CardSub", c["muted"], (FONT, 9)),
            ("CardText", c["text"], (FONT, 10)),
            ("CardMuted", c["muted"], (FONT, 10)),
            ("CardGood", c["good"], (FONT, 10, "bold")),
            ("CardWarn", c["warn"], (FONT, 10, "bold")),
            ("Empty", c["muted"], (FONT, 12)),
            ("HeroTitle", c["text"], (HEAD, 13, "bold")),
            ("DashHello", c["text"], (HEAD, 21, "bold")),
            ("CardStrong", c["text"], (HEAD, 10, "bold")),
        ]:
            s.configure(f"{name_}.TLabel", background=c["surface"], foreground=fg, font=font)
        s.configure("Link.TLabel", foreground=c["accent"], font=(FONT, 9, "bold"))
        s.configure("CardLink.TLabel", background=c["surface"], foreground=c["accent"],
                    font=(FONT, 9, "bold"))

        # Buttons
        s.configure("TButton", background=c["surface2"], foreground=c["text"],
                    bordercolor=c["surface2"], lightcolor=c["surface2"], darkcolor=c["surface2"],
                    focuscolor=c["surface2"], padding=(px(14), px(7)), relief="flat",
                    borderwidth=1)
        s.map("TButton",
              background=[("disabled", c["surface"]), ("pressed", c["border"]),
                          ("active", c["border"])],
              bordercolor=[("disabled", c["surface"]), ("active", c["border"])],
              lightcolor=[("disabled", c["surface"]), ("active", c["border"])],
              darkcolor=[("disabled", c["surface"]), ("active", c["border"])],
              foreground=[("disabled", c["muted"])])
        s.configure("Accent.TButton", background=c["accent"], foreground=c["accent_text"],
                    bordercolor=c["accent"], lightcolor=c["accent"], darkcolor=c["accent"],
                    focuscolor=c["accent"], padding=(px(18), px(8)), font=(HEAD, 10, "bold"))
        s.map("Accent.TButton",
              background=[("disabled", c["surface2"]), ("pressed", c["accent"]),
                          ("active", c["accent_hover"])],
              bordercolor=[("disabled", c["surface2"]), ("active", c["accent_hover"])],
              lightcolor=[("disabled", c["surface2"]), ("active", c["accent_hover"])],
              darkcolor=[("disabled", c["surface2"]), ("active", c["accent_hover"])],
              foreground=[("disabled", c["muted"])])

        s.configure("TCheckbutton", background=c["bg"], foreground=c["text"],
                    focuscolor=c["bg"], indicatorbackground=c["surface2"],
                    indicatorforeground=c["accent_text"])
        s.configure("Card.TCheckbutton", background=c["surface"], foreground=c["text"],
                    focuscolor=c["surface"], indicatorbackground=c["surface2"],
                    indicatorforeground=c["accent_text"], font=(HEAD, 10, "bold"))
        s.map("Card.TCheckbutton",
              background=[("active", c["surface"])],
              indicatorbackground=[("selected", c["accent"]), ("active", c["border"])])
        s.configure("Card.TRadiobutton", background=c["surface"], foreground=c["text"],
                    focuscolor=c["surface"], indicatorbackground=c["surface2"],
                    indicatorforeground=c["accent"], font=(HEAD, 10, "bold"))
        s.map("Card.TRadiobutton", background=[("active", c["surface"])],
              indicatorbackground=[("selected", c["surface2"]), ("active", c["border"])])
        s.configure("TCombobox", fieldbackground=c["surface2"], background=c["surface2"],
                    foreground=c["text"], arrowcolor=c["text"], bordercolor=c["border"],
                    lightcolor=c["surface2"], darkcolor=c["surface2"], padding=px(5),
                    selectbackground=c["surface2"], selectforeground=c["text"], arrowsize=px(12))
        s.map("TCombobox", fieldbackground=[("readonly", c["surface2"])],
              background=[("active", c["border"]), ("readonly", c["surface2"])],
              bordercolor=[("focus", c["accent"]), ("hover", c["accent"])],
              selectbackground=[("readonly", c["surface2"])],
              selectforeground=[("readonly", c["text"])],
              foreground=[("readonly", c["text"])])
        self.option_add("*TCombobox*Listbox.background", c["surface2"])
        self.option_add("*TCombobox*Listbox.foreground", c["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", c["accent"])
        self.option_add("*TCombobox*Listbox.selectForeground", c["accent_text"])
        s.map("TCheckbutton",
              background=[("active", c["bg"])],
              indicatorbackground=[("selected", c["accent"]), ("active", c["border"])])

        # Tabs
        s.configure("TNotebook", background=c["bg"], borderwidth=0, tabmargins=(0, 0, 0, 0),
                    bordercolor=c["border"], lightcolor=c["border"], darkcolor=c["border"])
        self.seg_tabs.set_colors(c)
        self.drv_list.set_colors(c)
        self.drv_panel.apply_colors(c)

        s.configure("Top.TNotebook", background=c["bg"], borderwidth=0, tabmargins=(0, 0, 0, 0),
                    bordercolor=c["bg"], lightcolor=c["bg"], darkcolor=c["bg"])
        self.side_nav.set_colors(c)
        self.foot_nav.set_colors(c)
        self.side_who.set_colors(c)
        self.hamburger.set_colors(c)
        self.win_controls.set_colors(c)
        self._tint_drag_strips()

        # Tables
        s.configure("Treeview", background=c["surface"], fieldbackground=c["surface"],
                    foreground=c["text"], rowheight=px(34), borderwidth=0, relief="flat",
                    font=(FONT, 10))
        s.configure("Treeview.Heading", background=c["surface2"], foreground=c["muted"],
                    relief="flat", borderwidth=0, padding=(px(8), px(9)), font=(HEAD, 9, "bold"))
        s.map("Treeview.Heading", background=[("active", c["border"])])
        # Replacing the whole map also avoids the old Tk bug that ignores row-tag colours.
        s.map("Treeview", background=[("selected", c["select"])],
              foreground=[("selected", c["text"])])
        s.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        for t in self.pkg_tabs:
            t.configure_tags(c)
        self._inst_colors(c)
        self.intel_card.set_colors(c)

        self._style_scrollbars(c)
        s.configure("Pct.TLabel", font=(FONT, 10, "bold"))
        s.configure("TEntry", fieldbackground=c["surface"], foreground=c["text"],
                    insertcolor=c["text"], bordercolor=c["border"], lightcolor=c["border"],
                    darkcolor=c["border"], padding=px(6))
        s.map("TEntry", bordercolor=[("focus", c["accent"])], lightcolor=[("focus", c["accent"])],
              darkcolor=[("focus", c["accent"])])
        s.configure("Horizontal.TScale", background=c["surface"], troughcolor=c["surface2"],
                    bordercolor=c["border"], lightcolor=c["accent"], darkcolor=c["accent"],
                    gripcount=0)
        s.map("Horizontal.TScale", background=[("active", c["accent_hover"])])
        for pp in self._page_progress.values():
            pp.apply_colors(c)

        for card in self._cards:
            card.configure(bg=c["surface"], highlightbackground=c["border"],
                           highlightcolor=c["border"])
            round_card_corners(card, c, px)
        for nb in self._round_notebooks:
            round_card_corners(nb, c, px, flush=True)
        if self.SIDE_RADIUS:
            round_card_corners(self.side_panel, c, px, flush=True, inner=c["sidebar"], edge="",
                               radius=self.SIDE_RADIUS, inner_bottom=c["sidebar2"])
        tk.Misc.lift(self._edge)
        self.log_box.configure(bg=c["surface"], fg=c["text"], insertbackground=c["text"])
        for tag, col in (("err", c["bad"]), ("ok", c["good"]), ("warn", c["warn"]),
                         ("dim", c["muted"])):
            self.log_box.tag_configure(tag, foreground=col)

        self.cleanup.set_colors(c)
        self.cleaner.apply_colors(c)
        self.settings_tab.apply_colors(c)
        self.shutdown_tab.apply_colors(c)
        self.monitor_tab.apply_colors(c)
        self.dashboard.apply_colors(c)
        # The Dark/Light buttons' style follows the theme: set it before the buttons are
        # recoloured, so they are drawn once, in the right style (and from the cache).
        for bname, style in self.settings_tab.theme_button_styles(name).items():
            getattr(self.settings_tab, "btn_" + bname).set_style_quietly(style)
        GradientButton.apply_colors(c)
        self.uninstaller.configure_tags(c)
        self.startup.configure_tags(c)
        self.junk.configure_tags(c)
        self._update_logo(c)
        self._update_title_icon()
        if hasattr(self, "_drv"):
            self._drv_render()                  # status card icon colours
        if hasattr(self, "drv_orb"):
            self.drv_orb._draw()
        if getattr(self, "_side_dim", 0.0) > 0:  # a Welcome card is chosen: keep the panel greyed
            self._paint_sidebar()
        if hasattr(self, "welcome"):
            self.welcome._draw()
        set_titlebar_dark(self, name == "dark")
        self._apply_glass()
        self.settings_tab.refresh()

    # ---- thread -> UI plumbing -------------------------------------------
    def _pump(self):
        """Run screen updates queued by background threads. It reschedules itself no matter what:
        one failing update must never stop all the later ones."""
        try:
            for _ in range(1000):
                try:
                    fn = self.ui_queue.get_nowait()
                except queue.Empty:
                    break
                try:
                    fn()
                except Exception:
                    self.report_error("a screen update", *sys.exc_info())
            self._watch_task()
        finally:
            self.after(100, self._pump)

    def ui(self, fn):
        self.ui_queue.put(fn)

    # ---- background tasks and unexpected errors ------------------------------------------
    def run_task(self, target, args=(), critical=False):
        """Start the thread behind a busy task. critical: it changes the PC (install, update,
        remove, clean), so closing the app asks first. If the thread or its final screen update
        fails, the watchdog releases the busy state so the app stays usable."""
        t = threading.Thread(target=target, args=args, daemon=True)
        self._task_thread, self._task_critical, self._task_idle = t, critical, 0
        t.start()

    def _watch_task(self):
        t = self._task_thread
        if not self.busy or t is None or t.is_alive() or not self.ui_queue.empty():
            self._task_idle = 0
            return
        self._task_idle += 1
        if self._task_idle < 20:                    # about 2 seconds with nothing left to happen
            return
        self._task_thread, self._task_critical = None, False
        self.log("ERROR: the task stopped unexpectedly. Details are in " + crash_log_path())
        self._recover_tabs()
        self._set_busy(False, "The task stopped unexpectedly - see the log.", ok=False)

    def _recover_tabs(self):
        """Clear 'still scanning' flags a failed task left behind, so each page can run again."""
        for tab in [*self.pkg_tabs, self.uninstaller, self.cleaner, self.junk]:
            for flag in ("checking", "scanning"):
                if getattr(tab, flag, False):
                    setattr(tab, flag, False)
                    self.set_nav_badge(tab, "!", "bad")

    def report_error(self, where, exc_type, exc, tb):
        """Log an unexpected error (file + on-screen log). Repeats of the same one are counted,
        not spammed."""
        try:
            last = traceback.extract_tb(tb)[-1] if tb else None
            sig = (exc_type.__name__, last.filename if last else "", last.lineno if last else 0)
            n = self._error_seen[sig] = self._error_seen.get(sig, 0) + 1
            if n <= 3:
                write_crash_log(where, "".join(traceback.format_exception(exc_type, exc, tb)))
            if n == 1:
                self.log(f"ERROR: unexpected problem during {where}: {exc_type.__name__}: {exc}")
        except Exception:
            pass

    def log(self, msg):
        stamp = time.strftime("%H:%M:%S")

        def _do():
            if msg.startswith("ERROR") or "[FAILED]" in msg or "failed" in msg.lower()[:30]:
                tag = "err"
            elif "[OK]" in msg:
                tag = "ok"
            elif msg.startswith(("Note", "WARNING")):
                tag = "warn"
            else:
                tag = None
            self.log_box.configure(state="normal")
            self.log_box.insert("end", stamp + "  ", ("dim",))
            self.log_box.insert("end", msg + "\n", (tag,) if tag else ())
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
            if tag == "err" and not self._log_open:     # something went wrong: show what
                self._set_log_open(True)
        self.ui(_do)

    def ask_from_thread(self, title, msg) -> bool:
        ev, box = threading.Event(), {"r": False}

        def _do():
            try:
                box["r"] = messagebox.askyesno(title, msg, parent=self)
            finally:
                ev.set()                      # never leave the waiting thread stuck
        self.ui(_do)
        ev.wait()
        return box["r"]

    def _set_busy(self, busy, status=None, ok: "bool | None" = True):
        if busy:                            # the page that starts a task owns its progress
            self._task_owner = getattr(self, "_force_owner", None) or self._current_page()
        owner = self._page(self._task_owner or self._current_page())
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.btn_scan.configure(state=state)
        if not busy and self._drv["state"] in ("scanning", "installing"):
            # the task ended without its own result (cancelled, crashed): back to before
            self.drv_list.status = {k: v for k, v in self.drv_list.status.items() if v[0] != "busy"}
            self._drv_set(self._drv["prev"])
        self.drv_list._draw()                     # header and rows grey out while busy
        self._refresh_install_btn()
        self.btn_intel_install.configure(
            state="normal" if (self.intel_info and not busy) else "disabled")
        if busy:
            owner.bar.begin()
        else:
            owner.bar.finish(ok)        # fills to 100% (green), red on failure, empty if None
        for tab in [*self.pkg_tabs, self.cleaner, self.uninstaller, self.startup, self.junk]:
            try:                                  # one page failing must not leave others locked
                tab.set_enabled(not busy)
            except Exception:
                self.report_error("updating a page", *sys.exc_info())
        if status is not None:
            owner.set_status(status)
        if not busy:
            self._task_owner = None
        self._show_page_progress()          # other task pages now say which page is busy / free

    def dash_record(self, key, **data):
        """Remember a tab's latest scan result for the Dashboard (saved between runs)."""
        try:
            self._dash_record(key, data)
        except Exception:
            self.report_error("saving dashboard results", *sys.exc_info())

    def _dash_record(self, key, data):
        data["at"] = time.time()
        dash = self.settings.setdefault("dash", {})
        res = dash.setdefault("res", {})
        res[key] = data
        d = getattr(self, "dashboard", None)
        if key in DASH_UPDATE_KEYS and not (d is not None and d._step_i >= 0):
            self._dash_hist_push()          # during 'Check everything' only the final total counts
        save_settings(self.settings)
        if d is not None:
            d.refresh()

    def _dash_hist_push(self):
        """Add the current total of available updates to the trend (one point per change)."""
        dash = self.settings.setdefault("dash", {})
        res = dash.get("res", {})
        known = [k for k in DASH_UPDATE_KEYS if k in res]
        if not known:
            return
        now = time.time()
        total = sum(res[k].get("updates", 0) for k in known)
        hist = dash.setdefault("upd_hist", [])
        if not hist or hist[-1][1] != total or now - hist[-1][0] > 6 * 3600:
            hist.append([now, total])
            del hist[:-12]

    def progress_to(self, milestone, cap=None, speed=None):
        """Move the running task's bar to a real milestone (0-1). Safe from worker threads."""
        self.ui(lambda: self._page(self._task_owner or self._current_page()).bar.advance(
            milestone, cap, speed))

    # ---- per-page progress -------------------------------------------------
    # No page shows the bar: the scan orbs show the progress. (Pages keep the status line
    # and, where they have one, the details link.)
    BARLESS_PAGES = ("Drivers", "Programs", "Python", ".NET", "VC++", "Cleanup", "Uninstaller")
    NO_PROGRESS_PAGES = ("Welcome", "Settings", "Monitor", "Shutdown Scheduler",
                         "Startup Apps")                 # its scan orb shows the progress

    def _current_page(self):
        try:
            return self.top_nb.tab(self.top_nb.select(), "text")
        except tk.TclError:
            return "Drivers"

    def _page(self, title):
        pp = self._page_progress.get(title)
        if pp is None:
            pp = self._page_progress[title] = PageProgress(self, title)
        return pp

    def _show_page_progress(self):
        """Show the open page's own bar and status (or nothing on pages without tasks)."""
        if not hasattr(self, "prog_box"):
            return
        title = self._current_page()
        if title in self.NO_PROGRESS_PAGES:
            self.prog_box.pack_forget()
            return
        if not self.prog_box.winfo_manager():
            self.prog_box.pack(fill="x", after=self.top_nb)
        pp = self._page(title)
        if self._shown_progress is not pp:
            if self._shown_progress is not None:
                self._shown_progress.bar.pack_forget()
            if title in self.BARLESS_PAGES:         # status line only, a little room above it
                self._srow.pack_configure(pady=(self.px(10), 0))
            else:
                self._srow.pack_configure(pady=0)
                pp.bar.pack(fill="x", pady=(self.px(12), self.px(6)), before=self._srow)
            self._shown_progress = pp
        pp.refresh()

    def _refresh_install_btn(self):
        n = len(self.selected)
        if self._drv["state"] == "installing":
            text = "Installing\u2026"
        else:
            text = f"Install {n} driver{'s' if n != 1 else ''}" if n else "Install selected"
        self.btn_install.configure(text=text, state="normal" if (n and not self.busy) else "disabled")
        self._drv_panel_sync()

    def _drv_panel_sync(self):
        """Redraw the Drivers results panel from the page's current state."""
        p = getattr(self, "drv_panel", None)
        if p is not None and getattr(self, "c", None):
            if self.drv_src.view == 0 and self.drv_src.sel not in self.updates:
                self.drv_src.sel = None
            p.set_tabs(self.drv_src.tabs())
            p.refresh()

    # ---- selection --------------------------------------------------------
    def _toggle(self, iid):
        if self.busy:
            return
        self.selected ^= {iid}
        self.drv_list._draw()
        self._refresh_install_btn()

    def _set_all(self, value):
        if self.busy:
            return
        self.selected = set(self.updates) if value else set()
        self.drv_list._draw()
        self._refresh_install_btn()

    # ---- scan -------------------------------------------------------------
    def start_scan(self):
        if self.busy:
            return
        self.seg_tabs.set_count(0, "\u2026")
        self.seg_tabs.set_count(1, "\u2026")
        self._intel_badge("")
        self.set_nav_badge(self.drivers_page, "\u2026", "muted")
        self.selected.clear()
        self.inst_list.set_loading()
        self._inst_sync_toggle()
        self._drv_set("scanning")
        self._set_busy(True, "Scanning\u2026 this can take a minute or two.")
        self._drv_steps = {}                              # step -> (result text, kind), for the scan screen
        self._drv_cancel = threading.Event()             # set by Abort Scan
        self.drv_orb.begin_scan()
        self.run_task(self._scan_worker, (self._drv_cancel,))

    def _drv_step(self, key, text, kind=None):
        """A scan step finished: the scan screen ticks it off (as its ring gets there)."""
        if not self._drv_cancel.is_set():
            self._drv_steps[key] = (text, kind)

    def _scan_worker(self, cancel):
        installed, updates, errors = [], [], []
        self.progress_to(0.03, 0.18)
        self.log("Reading installed drivers...")
        try:
            installed = get_installed_drivers()
            self.log(f"Found {len(installed)} installed drivers.")
            n = len(installed)
            self.ui(lambda: self._drv_step("installed", f"{n:,} found"))
        except Exception as e:
            errors.append(f"Could not read installed drivers: {e}")
            self.ui(lambda: self._drv_step("installed", "error", "bad"))
        if cancel.is_set():
            self.ui(self._drv_aborted)
            return
        self.progress_to(0.20, 0.80)    # the Windows Update search is the slow part
        self.log("Checking Windows Update for driver updates...")
        try:
            updates = scan_driver_updates()
            k = len(updates)
            self.ui(lambda: self._drv_step("wu", f"{k} update{'s' if k != 1 else ''}" if k else "none needed",
                                           "warn" if k else "good"))
        except Exception as e:
            errors.append(
                f"Windows Update search failed: {e}\n"
                "Check your internet connection and that the 'Windows Update' "
                "service is running and not blocked by a policy."
            )
            self.ui(lambda: self._drv_step("wu", "error", "bad"))
        for e in errors:
            self.log("ERROR: " + e)
        if cancel.is_set():
            self.ui(self._drv_aborted)
            return
        self.progress_to(0.82, 0.95)

        intel_adapters = find_intel_wifi(installed)
        intel_latest, intel_err = None, None
        intel = self._intel_check(installed, updates)
        if intel_adapters:
            try:
                intel_latest = fetch_intel_latest(self._intel_catalog)
                self.log(f"Intel's latest Wi-Fi package: {intel_latest['version']}")
            except IntelBlocked as e:
                intel_err = e
                self.log(f"{e} - compare versions by hand on the Intel Wi-Fi tab.")
            except Exception as e:
                intel_err = e
                self.log(f"Intel Wi-Fi check failed: {e}")
        self.ui(lambda: self._drv_step("intel", *intel))
        if cancel.is_set():
            self.ui(self._drv_aborted)
            return
        nv = self._nvidia_check(installed, updates)
        self.ui(lambda: self._drv_step("nvidia", *nv))
        if cancel.is_set():
            self.ui(self._drv_aborted)
            return
        amd = self._amd_check(installed, updates)
        self.ui(lambda: self._drv_step("amd", *amd))
        if cancel.is_set():
            self.ui(self._drv_aborted)
            return
        self.ui(lambda: self._scan_done(installed, updates, errors,
                                        intel_adapters, intel_latest, intel_err))

    def _nvidia_check(self, installed, updates):
        """Ask NVIDIA for the newest driver for this PC's NVIDIA card; a newer one than the
        installed driver joins the updates (unless Windows Update already offers one for the
        card). Returns the scan step's (text, kind)."""
        gpus = find_nvidia_gpus(installed)
        if not gpus:
            return "no NVIDIA card", None
        gpu = gpus[0]
        name = gpu.get("DeviceName") or "NVIDIA graphics"
        have = nvidia_version(gpu.get("DriverVersion"))
        self.log(f"Checking NVIDIA for the latest {name} driver (installed: {have or 'unknown'})...")
        try:
            info = fetch_nvidia_latest(name)
        except Exception as e:
            self.log(f"NVIDIA check failed: {e}")
            return "couldn't check", "bad"
        self.log(f"NVIDIA's latest driver for {name}: {info['version']} ({info['date'] or 'no date'})")
        if have and version_tuple(info["version"]) <= version_tuple(have):
            return "up to date", "good"
        if any("nvidia" in (u.get("manufacturer") or "").lower() and driver_kind(u.get("klass")) == "Display"
               for u in updates):
            return "on Windows Update", "warn"
        updates.append({
            "id": "nvidia:" + info["version"], "source": "nvidia", "nv": info, "installed": have,
            "title": f"NVIDIA - Display - {info['version']}", "manufacturer": "NVIDIA", "model": name,
            "klass": "Display", "date": info["date"], "size": info["size"],
            "note": f"installed {have} \u00b7 from NVIDIA" if have else "from NVIDIA"})
        return f"{info['version']} available", "warn"

    def _intel_check(self, installed, updates):
        """Compare every Intel device's driver with Intel's own catalog (what Intel's Driver &
        Support Assistant reads); newer ones join the updates unless Windows Update offers one
        for the same device. Returns the scan step's (text, kind)."""
        self._intel_catalog = None
        ids = " ".join(f"{d.get('HardWareID') or ''} {d.get('DeviceID') or ''}" for d in installed).upper()
        if "VEN_8086" not in ids and "VID_8087" not in ids:
            return "no Intel devices", None
        self.log("Checking Intel's driver catalog...")
        try:
            self._intel_catalog = fetch_intel_catalog()
            found = intel_catalog_updates(installed, self._intel_catalog)
        except Exception as e:
            self.log(f"Intel check failed: {e}")
            return "couldn't check", "bad"
        wu_models = {(u.get("model") or "").lower() for u in updates}
        added = 0
        for f in found:
            self.log(f"Intel: {f['device']} has {f['have']}, Intel offers {f['version']} ({f['name']} {f['package']})")
            if f["device"].lower() in wu_models:
                continue
            updates.append({
                "id": f"intel:{f['device']}:{f['version']}", "source": "intel", "vendor": f, "installed": f["have"],
                "title": f"Intel - {driver_kind(f['klass']) if f['klass'] else 'Driver'} - {f['version']}",
                "manufacturer": "Intel", "model": f["device"], "klass": f["klass"], "date": f["date"],
                "size": f["size"], "note": f"installed {f['have']} \u00b7 from Intel"})
            added += 1
        return (f"{added} update{'s' if added != 1 else ''}", "warn") if added else ("up to date", "good")

    def _amd_check(self, installed, updates):
        """AMD Radeon: compare the installed Adrenalin release with AMD's newest one."""
        gpus = find_amd_gpus(installed)
        if not gpus:
            return "no AMD card", None
        name = gpus[0].get("DeviceName") or "AMD Radeon graphics"
        have = amd_installed_version()
        self.log(f"Checking AMD for the latest Adrenalin driver (installed: {have or 'unknown'})...")
        try:
            info = fetch_amd_latest()
        except Exception as e:
            self.log(f"AMD check failed: {e}")
            return "couldn't check", "bad"
        self.log(f"AMD's latest Adrenalin driver: {info['version']} ({info['date']})")
        if have and full_version(info["version"]) <= full_version(have):
            return "up to date", "good"
        if any(re.search(r"\bamd\b|advanced micro|\bati\b", u.get("manufacturer") or "", re.I)
               and driver_kind(u.get("klass")) == "Display" for u in updates):
            return "on Windows Update", "warn"
        updates.append({
            "id": "amd:" + info["version"], "source": "amd", "vendor": info, "installed": have,
            "title": f"AMD - Display - Adrenalin {info['version']}", "manufacturer": "AMD", "model": name,
            "klass": "Display", "date": info["date"], "size": "about 50 MB (setup)",
            "note": f"installed {have} \u00b7 from AMD" if have else "from AMD"})
        return f"{info['version']} available", "warn"

    def abort_driver_scan(self):
        """Abort Scan on the Drivers scan screen. The scan only reads, so nothing needs
        undoing. A Windows Update search can't be interrupted, so the screen goes back to the
        start at once and the scan ends (its results dropped) when the search returns."""
        if self.drv_orb.mode != "scan" or self._drv_cancel.is_set():
            return
        self._drv_cancel.set()
        self.log("Driver scan aborted.")
        self.drv_orb.abort()
        if self._drv["state"] == "scanning":
            self.status.set("Stopping the scan... (waiting for Windows Update to answer)")
        else:                                  # reading had finished; only the animation ran
            self._drv_reset()
            self.status.set("Scan aborted. Nothing was changed.")

    def _drv_aborted(self):
        """The worker noticed Abort Scan and stopped."""
        self._drv_reset()                     # before _set_busy, which would restore the old state
        self._set_busy(False, "Scan aborted. Nothing was changed.", ok=None)
        self.drv_orb.abort()

    def _drv_reset(self):
        """Back to 'not scanned': the aborted scan's half-read results are dropped."""
        self._drv_steps = {}
        self.updates.clear()
        self.selected.clear()
        self.seg_tabs.set_count(0, "")
        self.seg_tabs.set_count(1, "")
        self._intel_badge("")
        self.set_nav_badge(self.drivers_page, None)
        self.inst_list.set_empty("search", "No scan yet",
                                 "Scan your drivers to list everything installed on this PC.")
        self._inst_sync_toggle()
        self._drv_set("new")

    def _set_intel_status(self, text, kind):
        self.intel_status_var.set(text)
        self.intel_status_lbl.configure(style={"good": "CardGood.TLabel",
                                               "warn": "CardWarn.TLabel"}.get(kind, "CardMuted.TLabel"))

    def _update_intel_tab(self, adapters, latest, err):
        self.intel_info = latest
        self.intel_adapters = adapters
        self._intel_scanned = True
        self._intel_latest = (latest["version"], False) if latest else None
        try:
            self._update_intel_texts(adapters, latest, err)
        finally:
            self._intel_refresh()

    def _update_intel_texts(self, adapters, latest, err):
        if not adapters:
            self.intel_adapter_var.set("No Intel Wi-Fi adapter detected.")
            self.intel_installed_var.set("-")
            self.intel_latest_var.set("-")
            self._set_intel_status("", None)
            self._intel_badge("")                # no adapter: nothing to flag
            self._intel_primary(open_page=False)
            return
        first_ver = adapters[0].get("DriverVersion") or "?"
        self.intel_adapter_var.set("; ".join(a.get("DeviceName") or "?" for a in adapters))
        self.intel_installed_var.set("; ".join(
            f"{a.get('DriverVersion') or '?'} ({a.get('DriverDate') or 'no date'})"
            for a in adapters))
        if not latest:
            # Can't read Intel's page: make opening it the main action.
            self._intel_primary(open_page=True)
            if self.intel_manual_var.get().strip():
                self.compare_intel_manual()      # reuse the version typed earlier
                return
            if isinstance(err, IntelBlocked):
                self.intel_latest_var.set("Check on Intel's site")
                self._set_intel_status(
                    "Intel's website blocks automatic version checks, so this one is compared "
                    "by hand: open Intel's download page, then type the version it shows (for "
                    "example 24.10.0) below and press Compare.", None)
            else:
                self.intel_latest_var.set("Could not check automatically")
                self._set_intel_status(
                    f"Could not read Intel's site ({err}). Open Intel's download page and type "
                    "the version it shows below to compare. Nothing is assumed about your "
                    "driver.", "warn")
            self._intel_badge("Check")
            return
        self._intel_primary(open_page=False)
        self.intel_latest_var.set(f"{latest['version']} package")
        self._show_intel_comparison(latest["version"])

    def _intel_primary(self, open_page):
        """Highlight either the install button (page read OK) or the open-page button."""
        self.btn_intel_open.configure(style="Accent.TButton" if open_page else "TButton")

    def _show_intel_comparison(self, latest_ver, manual=False):
        adapters = self.intel_adapters or []
        first_ver = adapters[0].get("DriverVersion") or "?"
        latest_t = version_tuple(latest_ver)
        older = [a for a in adapters if version_tuple(a.get("DriverVersion")) < latest_t]
        if older:
            how = ("download it from Intel's page and run it. " if manual else "")
            self._set_intel_status(
                f"Intel has a newer package ({latest_ver}) than your installed driver - {how}"
                "Intel's package does not update every adapter model, so if it installs "
                "and your version stays the same, you are already current.", "warn")
            self._intel_badge("Update", "warn")
        else:
            self._set_intel_status(
                "Your installed driver is the same as or newer than Intel's latest package.",
                "good")
            self._intel_badge("Current", "good")

    def compare_intel_manual(self):
        """Compare the version the user read on Intel's page with the installed driver."""
        if not getattr(self, "intel_adapters", None):
            self._set_intel_status("Run a scan first so the installed driver is known.", "warn")
            return
        typed = self.intel_manual_var.get().strip().lstrip("vV")
        if not re.fullmatch(r"\d+(\.\d+){1,3}", typed):
            self._set_intel_status(
                "Type the version exactly as Intel's page shows it, for example 24.10.0.",
                "warn")
            return
        self.intel_latest_var.set(f"{typed} package (typed by you)")
        self._intel_latest = (typed, True)
        self._show_intel_comparison(typed, manual=True)
        self._intel_refresh()

    def _scan_done(self, installed, updates, errors, intel_adapters, intel_latest, intel_err):
        self._installed = installed
        self._update_intel_tab(intel_adapters, intel_latest, intel_err)
        if installed:
            self.inst_list.set_items([{
                "name": d.get("DeviceName") or "Unknown device",
                "provider": d.get("DriverProviderName") or d.get("Manufacturer") or "",
                "version": d.get("DriverVersion") or "",
                "date": short_date(d.get("DriverDate")),
                "kind": driver_kind(d.get("DeviceClass")) if d.get("DeviceClass") else "Other",
            } for d in installed])
        else:
            self.inst_list.set_empty("alert", "Couldn't read the driver list",
                                     "The details below say what went wrong.")
        self._inst_sync_toggle()

        self.updates.clear()
        self.selected.clear()
        for n, u in enumerate(updates):
            self.updates[f"u{n}"] = u
        self.drv_list.set_rows(self._drv_rows())
        for iid, u in self.updates.items():          # what failed in the last install stays marked
            if u["id"] in self._drv_failed:
                self.drv_list.set_status(iid, "failed", "Failed last time")

        failed_scan = bool(errors and not updates)
        self.dash_record("drivers", updates=len(updates), installed=len(installed), err=failed_scan)
        self.set_nav_badge(self.drivers_page, "!" if failed_scan else str(len(updates)) if updates else "\u2713",
                           "bad" if failed_scan else "warn" if updates else "good")
        self.seg_tabs.set_count(0, str(len(updates)) if not failed_scan else "!",
                                "bad" if failed_scan else None)
        self.seg_tabs.set_count(1, str(len(installed)) if installed else "!",
                                None if installed else "bad")
        info = {"n": len(updates), "installed": len(installed), "at": time.time()}
        # The state goes first: _set_busy(False) would otherwise put back the one from before.
        if errors and not updates:
            self._drv_set("error", **info)
            self._set_busy(False, "Scan finished with errors - see the details.", ok=False)
        elif updates:
            self._drv_set("updates", **info)
            self._set_busy(False, f"{len(updates)} driver update(s) available. "
                                  "Tick the ones you want, then install them.")
            self.log(f"{len(updates)} driver update(s) available.")
        else:
            self._drv_set("ok", **info)
            self._set_busy(False, "Windows Update has no newer drivers for this PC.")
            self.log("No pending driver updates from Windows Update. "
                     "Note: GPU vendors (NVIDIA/AMD/Intel) often publish newer drivers "
                     "on their own sites than Windows Update carries.")
        self.drv_orb.finish(len(updates), failed_scan)   # the result pops up, then the page shows

    # ---- Intel Wi-Fi installer -------------------------------------------
    def start_intel_install(self):
        if self.busy or not self.intel_info:
            return
        info = self.intel_info
        if not messagebox.askyesno(
            "Intel Wi-Fi driver",
            f"Download Intel Wi-Fi package {info['version']} from Intel and run its installer?\n\n"
            "Your Wi-Fi will disconnect briefly during the install. If you are on Wi-Fi "
            "only, the app keeps running but you will be offline for a moment.\n\n"
            + ("The download is checked against the SHA-512 listed on Intel's page."
               if info.get("sha512") else
               "WARNING: no checksum could be read from Intel's page, so the download "
               "cannot be verified. It still comes from Intel's own download server."),
            parent=self,
        ):
            return
        self._set_busy(True, "Downloading Intel Wi-Fi installer...")
        self.run_task(self._intel_worker, (info,))

    def _intel_worker(self, info):
        last = [-1]

        def progress(done, total):
            pct = int(done * 100 / total) if total else 0
            if pct != last[0]:
                last[0] = pct
                self.ui(lambda: self.status.set(f"Downloading Intel installer... {pct}%"))
                self.progress_to(0.95 * pct / 100, 0.95 * pct / 100)   # real download progress
        try:
            path, verified = download_intel_installer(info, progress)
            self.log(f"Downloaded {path} "
                     + ("(checksum verified)" if verified else "(checksum NOT verified)"))
            os.startfile(path)  # runs Intel's installer; it asks for its own approvals
            self.log("Intel installer launched - follow its window, then rescan.")
            self.ui(lambda: self._set_busy(
                False, "Intel installer is running. Rescan when it finishes."))
        except Exception as e:
            self.log(f"ERROR: Intel download failed: {e}")
            self.ui(lambda: self._set_busy(False, "Intel download failed - see log.", ok=False))
            # keep the text: Python deletes "e" when this block ends, before the popup runs
            self.ui(lambda err=str(e): messagebox.showerror("Intel download failed", err, parent=self))

    # ---- install ----------------------------------------------------------
    def start_install(self):
        if self.busy:
            return
        chosen = [self.updates[i] for i in self.updates if i in self.selected]
        if not chosen:
            messagebox.showinfo("Nothing selected", "Tick at least one driver first.", parent=self)
            return
        names = "\n".join("  - " + u["title"] for u in chosen[:15])
        if len(chosen) > 15:
            names += f"\n  ...and {len(chosen) - 15} more"
        if not messagebox.askyesno(
            "Confirm install",
            f"Install {len(chosen)} driver(s)?\n\n{names}\n\n"
            "The screen may flicker, and a reboot may be needed afterwards.",
            parent=self,
        ):
            return
        self._drv_failed = {}
        # NVIDIA's, Intel's and AMD's drivers come from them: their own installers run once the
        # Windows Update ones are in
        self._nv_pending = [(iid, self.updates[iid]) for iid in self.updates
                            if iid in self.selected and self.updates[iid].get("source") in VENDOR_SOURCES]
        nv_ids = {iid for iid, _u in self._nv_pending}
        for iid in self.selected:
            self.drv_list.set_status(iid, "busy", "Waiting\u2026" if iid in nv_ids else "Installing\u2026")
        self._drv_set("installing", k=len(chosen))
        ids = [u["id"] for u in chosen if u.get("source") not in VENDOR_SOURCES]
        if not ids:
            self._start_nvidia_install()
            return
        self._set_busy(True, "Installing... do not shut down the PC.")
        self.run_task(self._install_worker, (ids, bool(self.restore_var.get())), critical=True)

    def _install_worker(self, ids, restore_point=True):
        status = ""
        try:
            self.progress_to(0.04, 0.12)
            if restore_point:
                self.log("Creating restore point...")
                status, msg = create_restore_point()
                if status == "off" and self.ask_from_thread(
                        "System Protection is off",
                        "System Protection (restore points) is turned off for your system drive, "
                        "so no restore point can be made.\n\nTurn it on now? Windows then keeps a "
                        "few restore points, using a small share of the drive.\n\nChoose No to "
                        "continue without a restore point, or to cancel next."):
                    ok, why = enable_system_protection()
                    self.log("System Protection turned on." if ok else f"Couldn't turn on System Protection: {why}")
                    if ok:
                        status, msg = create_restore_point()
                if status == "created":
                    self.log(f"Restore point created at {msg}: \"{RESTORE_POINT_NAME}\". If a driver "
                             "causes trouble, use Open System Restore on this page to go back.")
                    self.ui(lambda m=msg: self.status.set(f"Restore point created at {m}. Installing..."))
                else:
                    self.log(f"No restore point: {msg}")
                    if not self.ask_from_thread(
                        "No restore point",
                        "A restore point couldn't be created:\n\n" + msg[:400] +
                        "\n\nContinue installing without one?",
                    ):
                        self.log("Cancelled by user.")
                        self.ui(lambda: self._set_busy(False, "Cancelled.", ok=None))
                        return

            backups = []
            if self.settings.get("driver_backup", True):
                self.log("Backing up the drivers being replaced...")
                backups = backup_drivers(devices_for_updates(
                    getattr(self, "_installed", None) or [],
                    [u for u in self.updates.values() if u["id"] in ids]), self.log)
            self.progress_to(0.15, 0.93, 0.35)   # one long Windows Update call: creep slowly
            outcome = install_driver_updates(ids, self.log)
            self.log(f"Done: {outcome['ok']} succeeded, {outcome['failed']} failed.")
            names = [self.updates[i]["title"] for i in self.selected if i in self.updates
                     and outcome.get("results", {}).get(self.updates[i]["id"], (False,))[0]]
            if names:
                models = {(self.updates[i].get("model") or "").lower() for i in self.selected if i in self.updates
                          and outcome.get("results", {}).get(self.updates[i]["id"], (False,))[0]}
                kept = [b for b in backups if b["device"].lower() in models]
                add_history(f"Installed {len(names)} driver update{'s' if len(names) != 1 else ''}",
                            "; ".join(names)[:500], "driver",
                            {"type": "driver", "backups": kept} if kept else
                            {"type": "restore"} if restore_point and status == "created" else None)
            self.ui(lambda: self._install_done(outcome))
        except Exception as e:
            self.log(f"ERROR: {e}")
            self.ui(lambda: self._set_busy(False, "Install failed - see the details.", ok=False))
            # keep the text: Python deletes "e" when this block ends, before the popup runs
            self.ui(lambda err=str(e): messagebox.showerror("Install failed", err, parent=self))

    def _install_done(self, outcome):
        # Each row shows how it went while the summary is up; failures stay marked after the
        # rescan below (see _scan_done).
        results = outcome.get("results", {})
        for iid, u in self.updates.items():
            if iid not in self.selected or u.get("source") in VENDOR_SOURCES:
                continue
            ok, text = results.get(u["id"], (False, "No longer offered"))
            if ok:
                self.drv_list.set_status(iid, "ok", "Installed")
            else:
                self._drv_failed[u["id"]] = text
                self.drv_list.set_status(iid, "failed", text if text.lower().startswith("fail")
                                         else f"Failed · {text}")
        self._drv_set("updates")
        self._set_busy(False, f"Finished: {outcome['ok']} installed, {outcome['failed']} failed.",
                       ok=(outcome["failed"] == 0))
        msg = f"{outcome['ok']} installed, {outcome['failed']} failed."
        if outcome["reboot"]:
            msg += "\n\nA restart is required to finish installing."
        if getattr(self, "_nv_pending", None):
            msg += ("\n\nNext: the " + " and ".join(VENDOR_SOURCES[u["source"]] for _i, u in self._nv_pending)
                    + " drivers are downloaded and checked, then their own installers open.")
        messagebox.showinfo("Install complete", msg, parent=self)
        if getattr(self, "_nv_pending", None):
            self._start_nvidia_install()
            return
        self.start_scan()

    # ---- NVIDIA's, Intel's and AMD's installers -------------------------------
    def _start_nvidia_install(self):
        pending, self._nv_pending = list(getattr(self, "_nv_pending", None) or []), []
        if not pending:
            return
        for iid, _u in pending:
            self.drv_list.set_status(iid, "busy", "Waiting\u2026")
        self._set_busy(True, "Downloading drivers from their makers...")
        self.run_task(self._vendor_worker, (pending, bool(self.restore_var.get())))

    def _vendor_worker(self, pending, restore_point):
        """Download each driver from its maker, check it (signature, and Intel's checksum), and
        open its installer. One failing doesn't stop the others."""
        if restore_point:
            self.log("Creating restore point...")
            status, msg = create_restore_point()
            self.log(f"Restore point created at {msg}." if status == "created" else f"No restore point: {msg}")
        backups = []
        if self.settings.get("driver_backup", True):
            self.log("Backing up the drivers being replaced...")
            backups = backup_drivers(devices_for_updates(getattr(self, "_installed", None) or [],
                                                         [u for _i, u in pending]), self.log)
        opened, errors = 0, []
        for n, (iid, u) in enumerate(pending):
            src = u.get("source")
            maker = VENDOR_SOURCES.get(src, "the maker")
            info = u.get("nv") or u.get("vendor") or {}
            last = [-1]
            self.ui(lambda iid=iid: self.drv_list.set_status(iid, "busy", "Downloading\u2026"))

            def progress(done, total, iid=iid, maker=maker, n=n):
                pct = int(done * 100 / total) if total else 0
                if pct != last[0]:
                    last[0] = pct
                    self.ui(lambda: (self.status.set(f"Downloading the {maker} driver... {pct}%"),
                                     self.drv_list.set_status(iid, "busy", f"Downloading {pct}%")))
                    k = (n + pct / 100) / len(pending)
                    self.progress_to(0.95 * k, 0.95 * k)
            try:
                self.log(f"Downloading {maker} {u.get('model') or ''} {info.get('version', '')} from {info.get('url')}")
                if src == "nvidia":
                    path = download_nvidia_installer(info, progress)
                elif src == "intel":
                    path = download_intel_package(info, progress)
                else:
                    path = download_amd_installer(info, progress)
                self.log(f"Downloaded and checked {path}. Starting {maker}'s installer...")
                os.startfile(path)          # the maker's own installer: it asks for its approvals and options
                kept = [b for b in backups if b["device"].lower() == (u.get("model") or "").lower()]
                add_history(f"Started the {maker} driver {info.get('version', '')} install",
                            u.get("model") or "", "driver", {"type": "driver", "backups": kept} if kept else None)
                opened += 1
                self.ui(lambda iid=iid: self.drv_list.set_status(iid, "ok", "Installer opened"))
            except Exception as e:
                self.log(f"ERROR: {maker} driver download failed: {e}")
                errors.append(f"{maker}: {e}")
                self.ui(lambda iid=iid: self.drv_list.set_status(iid, "failed", "Download failed"))

        def done():
            self._drv_set("updates")
            if errors:
                self._set_busy(False, "A driver download failed - see the details.", ok=False)
                messagebox.showerror("Driver download", "\n\n".join(errors), parent=self)
            else:
                self._set_busy(False, f"{'Its installer is' if opened == 1 else 'Their installers are'} "
                                      "running. Follow the window, then scan again.")
        self.ui(done)


# Embedded artwork (logos, icons, the Inter font, the KIE pictures): data only, in pdu_art.py
from pdu_art import (  # noqa: E402
    LOGO_PNG, APP_ICON_PNG, EMBLEM_PNG, FONT_DATA, WELCOME_ART, UNINSTALL_ART, UPDATERS_ART,
    CLEANUP_ART, INTRO_ART)

DriverScanOrb.INFO_KEY, CleanerScanOrb.INFO_KEY, StartupScanOrb.INFO_KEY = "drivers", "cleanup", "startup"
ART_TABLES = (WELCOME_ART, UNINSTALL_ART, UPDATERS_ART, CLEANUP_ART, INTRO_ART)
RUNTIME_SPRITES = {}            # icon -> base64 PNG made while running (e.g. an installed browser's icon)


def sprite_png(key):
    """Base64 PNG for AAPainter.sprite: key = (icon, part) in one of ART_TABLES, or
    (icon, "icon") for a picture in RUNTIME_SPRITES."""
    if key[0] in RUNTIME_SPRITES and RUNTIME_SPRITES[key[0]]:
        return RUNTIME_SPRITES[key[0]]
    for table in ART_TABLES:
        if key[0] in table:
            return table[key[0]][key[1]]["png"]
    raise KeyError(key)


def main():
    install_crash_handlers()
    enable_dpi_awareness()
    load_embedded_fonts()
    scheduled = CHECK_ARG in sys.argv[1:]       # started by the automatic-check task
    if scheduled and app_window_open():
        return                                   # the app is already open: leave it be
    if not is_admin() and not scheduled:
        root = tk.Tk()
        root.withdraw()
        answer = messagebox.askyesno(
            "Administrator needed",
            "Installing drivers requires Administrator rights.\n\n"
            "Restart this program as Administrator now?\n"
            "(Choose 'No' to open it anyway - scanning works, installing will fail.)",
        )
        root.destroy()
        if answer:
            if relaunch_as_admin():
                return
            messagebox.showerror("Error", "Could not relaunch as Administrator.")
    try:
        app = App()
        if scheduled:                            # quietly, in the taskbar; says what it found when done
            app.scheduled_run = True
            app.ensure_tray()
            app.withdraw()
            app.after(4000, app.dashboard.check_all)
        app.mainloop()
    except Exception:
        write_crash_log("start-up", traceback.format_exc())
        ctypes.windll.user32.MessageBoxW(
            0, "PRO Driver Updater ran into a problem and has to close.\n\nDetails were saved to:\n"
            + crash_log_path(), "PRO Driver Updater", 0x10)


if __name__ == "__main__":
    main()
