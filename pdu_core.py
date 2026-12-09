"""Orbit: the work behind the pages, without any window. Drivers (Windows
Update, Intel, NVIDIA, AMD, backups), programs and runtimes (winget, Python, .NET, VC++),
clean-up, uninstalling, startup apps, the change history, junk finding, settings, the crash
log, scheduled checks and the app's own updates. driver_updater.py (the window) imports
everything from here."""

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
import pythoncom
import win32com.client

APP_VERSION = "1.2.0"   # bump for every release; the GitHub release tag must match (v1.2.0)
APP_NAME = "Orbit"                          # the app's name everywhere the user sees it (was PRO Driver Updater)
APP_WINDOW_TITLE = APP_NAME                  # also how a second copy of the app finds this one
THEME_NAMES = ("dark", "light")    # the window's PALETTES
SHUTDOWN_MAX_SECONDS = 315360000            # Windows' limit for /t (10 years)


CREATE_NO_WINDOW = 0x08000000

# Windows Update Agent result codes (OperationResultCode)
RESULT_TEXT = {
    0: "Not started",
    1: "In progress",
    2: "Succeeded",
    3: "Succeeded with errors",
    4: "Failed",
    5: "Aborted",
}


# --------------------------------------------------------------------------
# Admin helpers
# --------------------------------------------------------------------------
def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def relaunch_as_admin() -> bool:
    """Relaunch this script elevated (UAC prompt). Returns True if launched."""
    try:
        if getattr(sys, "frozen", False):   # packaged .exe: run the exe itself again
            params = subprocess.list2cmdline(sys.argv[1:])
        else:
            params = subprocess.list2cmdline(
                [os.path.abspath(sys.argv[0])] + sys.argv[1:]
            )
        rc = ctypes.windll.shell32.ShellExecuteW(
            None, "runas", sys.executable, params or None, None, 1
        )
        return rc > 32
    except Exception:
        return False


# --------------------------------------------------------------------------
# Data collection
# --------------------------------------------------------------------------
def fmt_date(value) -> str:
    if value is None:
        return ""
    try:
        return value.strftime("%Y-%m-%d")
    except Exception:
        return str(value)[:10]


def get_installed_drivers():
    """Installed PnP drivers via PowerShell/CIM. Returns a list of dicts."""
    ps = (
        "[Console]::OutputEncoding=[Text.Encoding]::UTF8; "
        "Get-CimInstance Win32_PnPSignedDriver | "
        "Where-Object { $_.DeviceName } | "
        "Select-Object DeviceName,DeviceClass,Manufacturer,DriverProviderName,DriverVersion,DeviceID,HardWareID,InfName,"
        "@{n='DriverDate';e={if($_.DriverDate){$_.DriverDate.ToString('yyyy-MM-dd')}else{''}}} | "
        "Sort-Object DeviceName | ConvertTo-Json -Compress"
    )
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive",
         "-ExecutionPolicy", "Bypass", "-Command", ps],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        creationflags=CREATE_NO_WINDOW, timeout=180,
    )
    out = (proc.stdout or "").strip()
    if proc.returncode != 0 and not out:
        raise RuntimeError((proc.stderr or "PowerShell failed").strip())
    if not out:
        return []
    data = json.loads(out)
    if isinstance(data, dict):  # PowerShell returns a bare object for 1 item
        data = [data]
    return data


def _com_date(obj, name):
    """A COM date property as YYYY-MM-DD, or "" if it can't be read. pywin32 needs the
    win32timezone module to turn COM dates into Python ones; one unreadable date must not
    fail the whole update search."""
    try:
        return fmt_date(getattr(obj, name, None))
    except Exception:
        return ""


def _scan_updates_inner():
    session = win32com.client.Dispatch("Microsoft.Update.Session")
    searcher = session.CreateUpdateSearcher()
    result = searcher.Search("IsInstalled=0 and Type='Driver' and IsHidden=0")
    found = []
    for i in range(result.Updates.Count):
        u = result.Updates.Item(i)
        size_mb = ""
        try:
            size_mb = f"{float(u.MaxDownloadSize) / 1048576:.1f} MB"
        except Exception:
            pass
        found.append({
            "id": str(u.Identity.UpdateID),
            "title": str(u.Title),
            "manufacturer": str(getattr(u, "DriverManufacturer", "") or ""),
            "model": str(getattr(u, "DriverModel", "") or ""),
            "klass": str(getattr(u, "DriverClass", "") or ""),
            "date": _com_date(u, "DriverVerDate"),
            "size": size_mb,
        })
    return found


WU_SEARCH_TIMEOUT = 300     # seconds; Windows Update can stall while it is busy with its own work


def scan_driver_updates(timeout=WU_SEARCH_TIMEOUT):
    """Search Windows Update for not-yet-installed drivers (own COM apartment). The search
    runs on its own thread so a stalled Windows Update can't leave the scan stuck forever."""
    box = {}

    def run():
        pythoncom.CoInitialize()
        try:
            box["result"] = _scan_updates_inner()
        except BaseException as e:
            box["error"] = e
        finally:
            pythoncom.CoUninitialize()

    t = threading.Thread(target=run, daemon=True, name="wu-search")
    t.start()
    t.join(timeout)
    if t.is_alive():
        raise TimeoutError(
            f"Windows Update did not answer within {timeout // 60} minutes. It is often busy "
            "with its own download or install; wait until it finishes (Settings > Windows "
            "Update) and scan again")
    if "error" in box:
        raise box["error"]
    return box["result"]


def _install_inner(update_ids, log):
    session = win32com.client.Dispatch("Microsoft.Update.Session")
    searcher = session.CreateUpdateSearcher()
    result = searcher.Search("IsInstalled=0 and Type='Driver' and IsHidden=0")

    wanted = set(update_ids)
    to_install = win32com.client.Dispatch("Microsoft.Update.UpdateColl")
    titles, ids = [], []
    for i in range(result.Updates.Count):
        u = result.Updates.Item(i)
        if str(u.Identity.UpdateID) in wanted:
            if not u.EulaAccepted:
                u.AcceptEula()
            to_install.Add(u)
            titles.append(str(u.Title))
            ids.append(str(u.Identity.UpdateID))

    if to_install.Count == 0:
        log("None of the selected updates are available any more "
            "(already installed or withdrawn). Rescan and try again.")
        return {"ok": 0, "failed": 0, "reboot": False, "results": {}}

    if to_install.Count != len(wanted):
        log(f"Note: only {to_install.Count} of {len(wanted)} selected updates "
            "are still available.")

    # Download
    log(f"Downloading {to_install.Count} driver(s)...")
    downloader = session.CreateUpdateDownloader()
    downloader.Updates = to_install
    dl = downloader.Download()
    if dl.ResultCode not in (2, 3):
        raise RuntimeError(
            f"Download failed: {RESULT_TEXT.get(dl.ResultCode, dl.ResultCode)} "
            f"(HRESULT {dl.HResult & 0xFFFFFFFF:#010x})"
        )

    # Install
    log("Installing...")
    installer = session.CreateUpdateInstaller()
    installer.Updates = to_install
    res = installer.Install()

    ok = failed = 0
    results = {}                         # update id -> (installed?, result text), for each row
    for i, title in enumerate(titles):
        r = res.GetUpdateResult(i)
        code = r.ResultCode
        text = RESULT_TEXT.get(code, str(code))
        results[ids[i]] = (code in (2, 3), text)
        if code in (2, 3):
            ok += 1
            log(f"  [OK]     {title}  ({text})")
        else:
            failed += 1
            log(f"  [FAILED] {title}  ({text}, HRESULT {r.HResult & 0xFFFFFFFF:#010x})")
    return {"ok": ok, "failed": failed, "reboot": bool(res.RebootRequired), "results": results}


def install_driver_updates(update_ids, log):
    pythoncom.CoInitialize()
    try:
        return _install_inner(update_ids, log)
    finally:
        pythoncom.CoUninitialize()


RESTORE_POINT_NAME = f"Before driver update ({APP_NAME})"

# Makes a restore point and proves it exists. Windows normally skips a new one when another
# was made in the last 24 hours (SystemRestorePointCreationFrequency); that limit is lifted
# for this one call and the original value put back. Prints CREATED|<time>, SKIPPED or OFF.
_RESTORE_PS = r"""
$ErrorActionPreference = 'Stop'
$key = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SystemRestore'
$name = 'SystemRestorePointCreationFrequency'
$old = (Get-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue).$name
$last = Get-ComputerRestorePoint -ErrorAction SilentlyContinue | Sort-Object SequenceNumber | Select-Object -Last 1
$before = if ($last) { $last.SequenceNumber } else { -1 }
try {
    Set-ItemProperty -Path $key -Name $name -Value 0 -Type DWord
    Checkpoint-Computer -Description '__NAME__' -RestorePointType MODIFY_SETTINGS
} catch {
    $m = $_.Exception.Message
    if ($m -match 'disabled|turned off|0x80070422|service cannot be started') { 'OFF|' + $m; exit 0 }
    throw
} finally {
    if ($null -eq $old) { Remove-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue }
    else { Set-ItemProperty -Path $key -Name $name -Value $old -Type DWord }
}
$new = Get-ComputerRestorePoint -ErrorAction SilentlyContinue | Sort-Object SequenceNumber | Select-Object -Last 1
if ($new -and $new.SequenceNumber -ne $before) {
    'CREATED|' + $new.ConvertToDateTime($new.CreationTime).ToString('HH:mm')
} else { 'SKIPPED' }
"""


def _powershell(script, timeout=300):
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        creationflags=CREATE_NO_WINDOW, timeout=timeout)
    return proc.returncode, (proc.stdout or "").strip(), (proc.stderr or "").strip()


def create_restore_point():
    """Make a restore point and check it really exists. Returns (status, message):
    'created' (message: its time), 'skipped' (Windows made none), 'off' (System Protection
    is off for the system drive) or 'error'."""
    try:
        rc, out, err = _powershell(_RESTORE_PS.replace("__NAME__", RESTORE_POINT_NAME))
    except (OSError, subprocess.TimeoutExpired) as e:
        return "error", str(e)
    line = (out.splitlines() or [""])[-1]
    if rc == 0 and line.startswith("CREATED|"):
        return "created", line.split("|", 1)[1]
    if rc == 0 and line.startswith("OFF|"):
        return "off", line.split("|", 1)[1]
    if rc == 0 and line == "SKIPPED":
        return "skipped", "Windows didn't create one (System Protection may be off)."
    msg = err or out or "Unknown error"
    if re.search(r"disabled|turned off|0x80070422", msg, re.I):
        return "off", msg
    return "error", msg


def open_system_restore(parent=None):
    """Open Windows' System Restore (to go back to a restore point)."""
    try:
        subprocess.Popen([os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "rstrui.exe")])
    except OSError as e:
        kw = {"parent": parent} if parent is not None else {}
        messagebox.showerror("System Restore", f"Couldn't open System Restore ({e}).", **kw)


def enable_system_protection():
    """Turn System Protection on for the system drive. Returns (ok, message)."""
    try:
        rc, out, err = _powershell("Enable-ComputerRestore -Drive \"$env:SystemDrive\\\" -ErrorAction Stop")
    except (OSError, subprocess.TimeoutExpired) as e:
        return False, str(e)
    return rc == 0, (err or out)


# --------------------------------------------------------------------------
# Intel Wi-Fi (Windows Update often lags behind Intel's own releases)
# --------------------------------------------------------------------------
INTEL_PAGE = ("https://www.intel.com/content/www/us/en/download/19351/"
              "intel-wireless-wi-fi-drivers-for-windows-10-and-windows-11.html")
INTEL_DOWNLOAD_PREFIX = "https://downloadmirror.intel.com/"
BROWSER_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")


def version_tuple(v):
    """'24.80.0.2' -> (24, 80, 0). Only the first three parts are compared,
    because Intel's package number (24.80.0) installs driver 24.80.0.x."""
    parts = re.findall(r"\d+", v or "")
    return tuple(int(p) for p in parts[:3])


def find_intel_wifi(installed):
    """Pick Intel Wi-Fi adapters out of the installed-driver list."""
    found = []
    for d in installed:
        name = d.get("DeviceName") or ""
        vendor = f"{d.get('DriverProviderName') or ''} {d.get('Manufacturer') or ''}"
        if ((d.get("DeviceClass") or "").upper() == "NET"
                and "intel" in vendor.lower()
                and re.search(r"wi-?fi|wireless|\bAX\d{3}|\bBE\d{3}", name, re.I)):
            found.append(d)
    return found


class IntelBlocked(RuntimeError):
    """Intel's site refused the automated request (bot protection, HTTP 403/429).
    This is expected, not a fault: the user compares versions by hand instead."""


def fetch_intel_latest(catalog=None):
    """Intel's newest Wi-Fi package, from Intel's catalog (see fetch_intel_catalog); falls back
    to reading Intel's Wi-Fi driver page. Returns {'version','url','sha512'|'sha1'}."""
    try:
        catalog = catalog if catalog is not None else fetch_intel_catalog()
    except RuntimeError:
        catalog = []
    best = None
    for entry in catalog:
        for f in entry.get("Files") or []:
            m = re.fullmatch(re.escape(INTEL_DOWNLOAD_PREFIX) + r"\d+/WiFi-(\d+(?:\.\d+)+)-Driver64-Win10-Win11\.exe",
                             f.get("Url") or "")
            if m and not entry.get("IsBeta") and (best is None or version_tuple(m[1]) > version_tuple(best["version"])):
                best = {"version": m[1], "url": f["Url"], "sha512": None, "sha1": (f.get("Hash") or "").lower()}
    if best:
        return best
    return _fetch_intel_page()


def _fetch_intel_page():
    """Read Intel's Wi-Fi driver page. Returns {'version','url','sha512'}.
    Raises IntelBlocked if Intel refuses automated requests, or RuntimeError if
    the page can't be read or understood, so the app never claims something it
    could not verify."""
    req = urllib.request.Request(
        INTEL_PAGE, headers={"User-Agent": BROWSER_UA, "Accept-Language": "en-US,en;q=0.9"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            html = r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        if e.code in (403, 429):
            raise IntelBlocked(f"Intel's site blocks automatic checks (HTTP {e.code})")
        raise RuntimeError(f"could not reach Intel's page ({e})")
    except Exception as e:
        raise RuntimeError(f"could not reach Intel's page ({e})")

    matches = re.findall(
        r"(https://downloadmirror\.intel\.com/\d+/WiFi-(\d+(?:\.\d+)+)-Driver64-Win10-Win11\.exe)",
        html)
    if not matches:
        raise RuntimeError("Intel's page layout was not recognised")
    url, ver = max(matches, key=lambda m: version_tuple(m[1]))
    hashes = set(h.lower() for h in re.findall(r"\b[0-9A-Fa-f]{128}\b", html))
    sha = next(iter(hashes)) if len(hashes) == 1 else None  # only trust an unambiguous one
    return {"version": ver, "url": url, "sha512": sha}


def download_intel_installer(info, progress):
    """Download Intel's installer to %TEMP% and verify its SHA-512 when known."""
    url = info["url"]
    if not url.startswith(INTEL_DOWNLOAD_PREFIX) or not url.lower().endswith(".exe"):
        raise RuntimeError("Refusing to download from an unexpected address.")
    dest = os.path.join(tempfile.gettempdir(), os.path.basename(url))
    digest = hashlib.sha512()
    req = urllib.request.Request(url, headers={"User-Agent": BROWSER_UA})
    with urllib.request.urlopen(req, timeout=60) as r, open(dest, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = r.read(1 << 20)
            if not chunk:
                break
            f.write(chunk)
            digest.update(chunk)
            done += len(chunk)
            progress(done, total)
    verified = False
    if info.get("sha1"):
        if hashlib.sha1(open(dest, "rb").read()).hexdigest() != info["sha1"]:
            _remove_quietly(dest)
            raise RuntimeError("Checksum mismatch - the download was deleted.")
        verified = True
    elif info.get("sha512"):
        if digest.hexdigest().lower() != info["sha512"].lower():
            try:
                os.remove(dest)
            except OSError:
                pass
            raise RuntimeError("Checksum mismatch - the download was deleted.")
        verified = True
    return dest, verified


# --------------------------------------------------------------------------
# NVIDIA graphics (Game Ready drivers reach Windows Update weeks late, if at all)
# --------------------------------------------------------------------------
NVIDIA_PRODUCTS_URL = "https://www.nvidia.com/Download/API/lookupValueSearch.aspx?TypeID=3"
NVIDIA_DRIVER_URL = ("https://gfwsl.geforce.com/services_toolkit/services/com/nvidia/services/"
                     "AjaxDriverService.php?func=DriverManualLookup&psid={psid}&pfid={pfid}&osID={os}"
                     "&languageCode=1033&beta=0&isWHQL=1&dltype=-1&dch=1&upCRD=0&qnf=0&sort1=0"
                     "&numberOfResults=1")
NVIDIA_DOWNLOAD_PREFIX = "https://us.download.nvidia.com/"


def find_nvidia_gpus(installed):
    """NVIDIA graphics cards in the installed-driver list."""
    return [d for d in installed if (d.get("DeviceClass") or "").upper() == "DISPLAY"
            and "nvidia" in f"{d.get('DeviceName') or ''} {d.get('DriverProviderName') or ''}".lower()]


def nvidia_version(win_ver):
    """Windows' driver version -> NVIDIA's: '32.0.16.2140' -> '621.40' (the last five
    digits of the last two parts)."""
    parts = (win_ver or "").split(".")
    digits = re.sub(r"\D", "", "".join(parts[-2:]))
    if len(digits) < 5:
        return ""
    d = digits[-5:]
    return f"{int(d[:3])}.{d[3:]}"


def _nv_get(url):
    req = urllib.request.Request(url, headers={"User-Agent": BROWSER_UA, "Accept-Language": "en-US,en;q=0.9"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return r.read().decode("utf-8", "replace")
    except Exception as e:
        raise RuntimeError(f"could not reach NVIDIA ({e})")


def fetch_nvidia_latest(gpu_name):
    """NVIDIA's newest Game Ready (WHQL, DCH) driver for this card, from the same lookup
    nvidia.com's driver search uses. Returns {'version', 'name', 'url', 'size', 'date',
    'details'}; raises RuntimeError when it can't be read, so nothing is assumed."""
    want = re.sub(r"^nvidia\s+", "", (gpu_name or "").strip(), flags=re.I).lower()
    xml = _nv_get(NVIDIA_PRODUCTS_URL)
    found = None
    for psid, name, pfid in re.findall(r'<LookupValue ParentID="(\d+)"[^>]*>\s*<Name>([^<]*)</Name>\s*'
                                       r'<Value>(\d+)</Value>', xml):
        if re.sub(r"^nvidia\s+", "", name.strip(), flags=re.I).lower() == want:
            found = (psid, pfid)
            break
    if not found:
        raise RuntimeError(f"NVIDIA's driver search doesn't list {gpu_name}")
    os_id = 135 if sys.getwindowsversion().build >= 22000 else 57          # Windows 11 / 10, 64-bit
    try:
        data = json.loads(_nv_get(NVIDIA_DRIVER_URL.format(psid=found[0], pfid=found[1], os=os_id)))
        info = data["IDS"][0]["downloadInfo"]
    except (ValueError, KeyError, IndexError, TypeError):
        raise RuntimeError("NVIDIA's driver lookup gave an answer that wasn't understood")
    url = info.get("DownloadURL") or ""
    if not url.startswith(NVIDIA_DOWNLOAD_PREFIX) or not url.lower().endswith(".exe"):
        raise RuntimeError("NVIDIA's driver lookup pointed to an unexpected address")
    try:
        date = datetime.datetime.strptime(info.get("ReleaseDateTime") or "", "%a %b %d, %Y").date().isoformat()
    except ValueError:
        date = ""
    return {"version": info.get("Version") or "", "url": url, "size": info.get("DownloadURLFileSize") or "",
            "name": urllib.parse.unquote(info.get("Name") or "GeForce Game Ready Driver"), "date": date,
            "details": info.get("DetailsURL") or ""}


def download_nvidia_installer(info, progress):
    """Download NVIDIA's installer to %TEMP% and check its digital signature (NVIDIA
    publishes no checksum): it must be validly signed by NVIDIA, or it is deleted."""
    url = info["url"]
    if not url.startswith(NVIDIA_DOWNLOAD_PREFIX) or not url.lower().endswith(".exe"):
        raise RuntimeError("Refusing to download from an unexpected address.")
    dest = os.path.join(tempfile.gettempdir(), os.path.basename(url))
    _download_file(url, dest, progress)
    _require_signer(dest, ("nvidia",), "NVIDIA")
    return dest


def _download_file(url, dest, progress, headers=None, hasher=None):
    """Stream url to dest in 1 MB chunks, reporting progress(done, total); feeds hasher."""
    req = urllib.request.Request(url, headers={"User-Agent": BROWSER_UA, **(headers or {})})
    with urllib.request.urlopen(req, timeout=60) as r, open(dest, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = r.read(1 << 20)
            if not chunk:
                break
            f.write(chunk)
            if hasher is not None:
                hasher.update(chunk)
            done += len(chunk)
            progress(done, total)


def _remove_quietly(path):
    try:
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
        else:
            os.remove(path)
    except OSError:
        pass


def _require_signer(path, words, company, cleanup=None):
    """The file must carry a valid Authenticode signature whose signer names the company
    (any of words); otherwise it (or cleanup) is deleted and RuntimeError is raised."""
    probe = [{"target": path}]
    try:
        verify_startup_entries(probe, timeout=300)
    except Exception as e:
        probe[0]["verified"], probe[0]["publisher"] = f"couldn't check ({e})", ""
    signer = (probe[0].get("publisher") or "").lower()
    if probe[0].get("verified") != "Signed" or not any(w in signer for w in words):
        _remove_quietly(cleanup or path)
        raise RuntimeError(f"The download isn't validly signed by {company} "
                           f"({probe[0].get('verified')}), so it was deleted.")


VENDOR_SOURCES = {"nvidia": "NVIDIA", "intel": "Intel", "intelwifi": "Intel", "amd": "AMD"}   # updates installed by their maker's installer


# --------------------------------------------------------------------------
# Intel: the catalog Intel's own Driver & Support Assistant reads (hardware IDs, versions,
# download addresses and SHA-1 hashes), so any Intel device can be checked, not only Wi-Fi.
# --------------------------------------------------------------------------
INTEL_CATALOG_URL = "https://dsadata.intel.com/data/en"


def fetch_intel_catalog():
    """Intel's software list: [{'Name', 'Version', 'Files': [...], 'Components': [...]}]."""
    req = urllib.request.Request(INTEL_CATALOG_URL, headers={"User-Agent": BROWSER_UA})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            raw = r.read(20 << 20)
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            data = json.loads(z.read("software-configurations.json"))
    except Exception as e:
        raise RuntimeError(f"could not read Intel's driver list ({e})")
    if not isinstance(data, list):
        raise RuntimeError("Intel's driver list wasn't understood")
    return data


def full_version(v):
    """'32.0.101.7092' -> (32, 0, 101, 7092): every part (graphics drivers differ in the last)."""
    return tuple(int(p) for p in re.findall(r"\d+", v or "")[:4])


def _os_tag():
    return "windows-11" if sys.getwindowsversion().build >= 22000 else "windows-10"


def _hwid_parts(hwid):
    """'PCI\\VEN_8086&DEV_7AF0&SUBSYS_00948086&REV_11' -> {'VEN_8086', 'DEV_7AF0', ...}"""
    body = (hwid or "").upper().split("\\")
    return set((body[1] if len(body) > 1 else body[0]).split("&"))


def _detect_match(pattern, part_sets):
    """Intel's detection value ('VEN_8086&DEV_2725&SUBSYS_*8086') against a device's IDs."""
    want = pattern.upper().split("&")
    return any(all(any(fnmatch.fnmatchcase(p, w) for p in parts) for w in want) for parts in part_sets)


def intel_catalog_updates(installed, catalog):
    """Intel devices on this PC whose driver Intel has a newer version of. Returns
    [{'device', 'have', 'version', 'name', 'url', 'sha1', 'size', 'date', 'klass', 'page'}]."""
    tag, found = _os_tag(), []
    for d in installed:
        ids = [d.get("HardWareID") or "", d.get("DeviceID") or ""]
        joined = " ".join(ids).upper()
        if "VEN_8086" not in joined and "VID_8087" not in joined:
            continue
        part_sets = [_hwid_parts(i) for i in ids if i]
        best = None
        for entry in catalog:
            if entry.get("IsBeta"):
                continue
            files = [f for f in entry.get("Files") or []
                     if (f.get("Url") or "").startswith(INTEL_DOWNLOAD_PREFIX)
                     and any(o.startswith(tag) and o.endswith("-64") for o in f.get("OperatingSystems") or [])]
            if not files:
                continue
            for comp in entry.get("Components") or []:
                osx = comp.get("OperatingSystemOverrides") or []
                if (comp.get("DetectionType") != "Default" or not comp.get("Version")
                        or (osx and not any(o.startswith(tag) and o.endswith("-64") for o in osx))):
                    continue
                if not any(_detect_match(p, part_sets) for p in comp.get("DetectionValues") or []):
                    continue
                v = full_version(comp["Version"])
                if best is None or v > best[0]:
                    best = (v, comp, entry, files[0])
        have = d.get("DriverVersion") or ""
        if best and best[0] > full_version(have):
            v, comp, entry, f = best
            found.append({
                "device": d.get("DeviceName") or "Intel device", "have": have, "version": comp["Version"],
                "name": re.sub(r"[®™*]", "", entry.get("Name") or "Intel driver").strip(),
                "package": entry.get("Version") or "", "url": f["Url"], "sha1": (f.get("Hash") or "").lower(),
                "size": f"{(f.get('Size') or 0) / (1 << 20):.0f} MB" if f.get("Size") else "",
                "date": (entry.get("DisplayReleaseDate") or "")[:10], "klass": d.get("DeviceClass") or "",
                "page": entry.get("Url") or ""})
    return found


def download_intel_package(info, progress):
    """Download an Intel package, check its SHA-1 against Intel's catalog and its signature,
    and return the installer to run (a zip is unpacked and its top-level setup used)."""
    url = info["url"]
    low = url.lower()
    if not url.startswith(INTEL_DOWNLOAD_PREFIX) or not low.endswith((".exe", ".zip")):
        raise RuntimeError("Refusing to download from an unexpected address.")
    dest = os.path.join(tempfile.gettempdir(), os.path.basename(url))
    digest = hashlib.sha1()
    _download_file(url, dest, progress, hasher=digest)
    if not info.get("sha1") or digest.hexdigest().lower() != info["sha1"]:
        _remove_quietly(dest)
        raise RuntimeError("The download doesn't match Intel's checksum, so it was deleted.")
    if low.endswith(".exe"):
        _require_signer(dest, ("intel",), "Intel")
        return dest
    folder = dest[:-4]
    _remove_quietly(folder)
    with zipfile.ZipFile(dest) as z:
        root = os.path.realpath(folder)
        for m in z.infolist():
            target = os.path.realpath(os.path.join(folder, m.filename))
            if not (target == root or target.startswith(root + os.sep)):
                raise RuntimeError("Intel's package contains an unsafe path.")
        z.extractall(folder)
    _remove_quietly(dest)
    tops = sorted((n for n in os.listdir(folder) if n.lower().endswith(".exe")),
                  key=lambda n: (not n.lower().startswith(("setup", "install")), n.lower()))
    if not tops:
        os.startfile(folder)
        raise RuntimeError("Intel's package has no installer to start; its folder was opened instead.")
    exe = os.path.join(folder, tops[0])
    _require_signer(exe, ("intel",), "Intel", cleanup=folder)
    return exe


# --------------------------------------------------------------------------
# AMD Radeon: AMD's driver page names the newest Adrenalin release; its small auto-detect
# installer picks the right driver for the card itself.
# --------------------------------------------------------------------------
AMD_DRIVERS_PAGE = "https://www.amd.com/en/support/download/drivers.html"
AMD_DOWNLOAD_PREFIX = "https://drivers.amd.com/drivers/"
_DISPLAY_CLASS_KEY = r"SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}"


def find_amd_gpus(installed):
    """AMD Radeon graphics in the installed-driver list."""
    return [d for d in installed if (d.get("DeviceClass") or "").upper() == "DISPLAY"
            and re.search(r"\bamd\b|radeon|advanced micro|\bati\b",
                          f"{d.get('DeviceName') or ''} {d.get('DriverProviderName') or ''}", re.I)]


def amd_installed_version():
    """The Adrenalin release installed ('25.10.1'), from the display driver's registry key."""
    import winreg
    best = ""
    try:
        cls = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, _DISPLAY_CLASS_KEY)
    except OSError:
        return ""
    with cls:
        for i in range(64):
            try:
                sub = winreg.EnumKey(cls, i)
            except OSError:
                break
            try:
                with winreg.OpenKey(cls, sub) as k:
                    v = str(winreg.QueryValueEx(k, "RadeonSoftwareVersion")[0])
            except OSError:
                continue
            if full_version(v) > full_version(best):
                best = v
    return best


def fetch_amd_latest():
    """{'version', 'url', 'date'} of AMD's newest WHQL Adrenalin auto-detect installer."""
    req = urllib.request.Request(AMD_DRIVERS_PAGE, headers={"User-Agent": BROWSER_UA,
                                                           "Accept-Language": "en-US,en;q=0.9"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            html = r.read().decode("utf-8", "replace")
    except Exception as e:
        raise RuntimeError(f"could not reach AMD ({e})")
    found = re.findall(r"(https://drivers\.amd\.com/drivers/installer/[\d.]+/whql/"
                       r"amd-software-adrenalin-edition-(\d+\.\d+\.\d+)-minimalsetup-(\d{6})_web\.exe)", html)
    if not found:
        raise RuntimeError("AMD's driver page layout was not recognised")
    url, ver, ymd = max(found, key=lambda m: full_version(m[1]))
    return {"version": ver, "url": url, "date": f"20{ymd[:2]}-{ymd[2:4]}-{ymd[4:]}"}


def download_amd_installer(info, progress):
    """Download AMD's auto-detect installer (AMD's server wants its own site as referrer)
    and check it's signed by AMD."""
    url = info["url"]
    if not url.startswith(AMD_DOWNLOAD_PREFIX) or not url.lower().endswith(".exe"):
        raise RuntimeError("Refusing to download from an unexpected address.")
    dest = os.path.join(tempfile.gettempdir(), os.path.basename(url))
    _download_file(url, dest, progress, headers={"Referer": "https://www.amd.com/"})
    _require_signer(dest, ("advanced micro devices", "amd"), "AMD")
    return dest


# --------------------------------------------------------------------------
# Software update checks: programs (winget), Python, .NET, Visual C++
# --------------------------------------------------------------------------
WINGET_NO_UPGRADE = 0x8A15002B  # winget: "no applicable upgrade" (already current)

DOTNET_INDEX_URLS = [
    "https://builds.dotnet.microsoft.com/dotnet/release-metadata/releases-index.json",
    "https://dotnetcli.blob.core.windows.net/dotnet/release-metadata/releases-index.json",
]
PYTHON_RELEASES_URL = "https://endoflife.date/api/python.json"
PYTHON_DOWNLOADS_URL = "https://www.python.org/downloads/"
DOTNET_DOWNLOADS_URL = "https://dotnet.microsoft.com/download/dotnet"
VCREDIST_PAGE_URL = "https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist"


def u32(rc):
    return rc & 0xFFFFFFFF


def run_cmd(args, timeout=120):
    """Run a command, return (returncode, stdout, stderr). Raises OSError if missing."""
    proc = subprocess.run(
        args, capture_output=True, text=True, encoding="utf-8", errors="replace",
        creationflags=CREATE_NO_WINDOW, timeout=timeout)
    return proc.returncode, proc.stdout or "", proc.stderr or ""


def winget_available():
    try:
        rc, _out, _err = run_cmd(["winget", "--version"], timeout=30)
        return rc == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def http_get_json(urls, timeout=30):
    last = None
    for url in urls:
        try:
            req = urllib.request.Request(
                url, headers={"User-Agent": BROWSER_UA, "Accept": "application/json"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return json.loads(r.read().decode("utf-8-sig", "replace"))
        except Exception as e:
            last = e
    raise RuntimeError(f"could not download version data ({last})")


def vkey(v, n=4):
    """'8.0.11-rc.1' -> (8, 0, 11, 0). Used to compare versions numerically."""
    parts = [int(p) for p in re.findall(r"\d+", (v or "").split("-")[0])][:n]
    return tuple(parts + [0] * (n - len(parts)))


def make_row(name, installed="", latest="", status="info", winget_id="",
             note="", url="", selectable=None, cmd=None):
    """One line in a software tab. status: update | ok | eol | info | unknown | manual.
    cmd: an argument list to run for the update instead of winget (used for pip)."""
    if selectable is None:
        selectable = bool(winget_id) and status == "update"
    return {"name": name, "id": winget_id or "", "installed": installed or "-",
            "latest": latest or "-", "status": status, "note": note, "url": url,
            "selectable": bool(selectable), "cmd": list(cmd) if cmd else None}


# ---- Programs (winget) ----------------------------------------------------
def parse_winget_table(text, min_cols=4):
    """Parse `winget upgrade` / `list` output (or `search`, min_cols=3: its 3rd column, the
    version, lands in "installed"). Returns (items, saw_table). Columns are located from the
    header line, so it also copes with other languages."""
    lines = text.splitlines()  # also splits on the \r winget uses for its spinner
    items, saw, table_no, i = [], False, 0, 0
    while i < len(lines):
        if i > 0 and re.fullmatch(r"\s*-{5,}\s*", lines[i]):
            cols = [m.start() for m in re.finditer(r"\S+(?: \S+)*", lines[i - 1])]
            if len(cols) >= min_cols:
                saw = True
                ends = cols[1:] + [None]
                j = i + 1
                while j < len(lines) and lines[j].strip():
                    line = lines[j]
                    # A real row lines up with the header; a summary sentence such as
                    # "3 upgrades available." does not, and ends the table.
                    if len(line) <= cols[1] or any(
                            len(line) > c and line[c - 1] != " " for c in cols[1:]):
                        break
                    f = [line[s:e].strip() for s, e in zip(cols, ends)]
                    if len(f) >= min_cols and f[1]:
                        items.append({
                            "name": f[0], "id": f[1],
                            "installed": re.sub(r"^[<>~]\s*", "", f[2]),
                            "available": f[3] if len(f) > 3 else "",
                            "source": f[4] if len(f) > 4 else "",
                            "explicit": table_no >= 1,
                            "truncated": "\u2026" in f[0] or "\u2026" in f[1],
                        })
                    j += 1
                table_no += 1
                i = j
                continue
        i += 1
    return items, saw


def check_programs():
    if not winget_available():
        raise RuntimeError("winget (Windows Package Manager) was not found. "
                           "Install 'App Installer' from the Microsoft Store, then check again.")
    rc, out, err = run_cmd(["winget", "upgrade", "--accept-source-agreements"], timeout=300)
    items, saw = parse_winget_table(out)
    if not saw:
        if re.search(r"No installed package|No applicable", out, re.I) or u32(rc) in (0, WINGET_NO_UPGRADE):
            return [], "winget reports no available upgrades."
        raise RuntimeError(f"winget gave output this app could not read (code {u32(rc):#010x}): "
                           + (out.strip() or err.strip())[:200])
    rows, truncated = [], 0
    for it in items:
        if it["truncated"]:
            truncated += 1
            rows.append(make_row(it["name"], it["installed"], it["available"], "manual", "",
                                 "winget cut this name short, so it can't be targeted safely. "
                                 "Run 'winget upgrade' in a wide terminal window."))
            continue
        note = f"Source: {it['source'] or 'unknown'}."
        if it["explicit"]:
            note += " winget lists this separately (pinned or needs explicit targeting)."
        rows.append(make_row(it["name"], it["installed"], it["available"], "update", it["id"], note))
    note = ("Only programs winget knows about are listed. "
            "Programs that update themselves may show here too.")
    if truncated:
        note += f" {truncated} entr{'y was' if truncated == 1 else 'ies were'} cut short by winget."
    return rows, note


def check_programs_full():
    """For the Programs tab: (outdated rows, up-to-date rows, note, untracked).
    Outdated comes from `winget upgrade` (as before). Up to date = programs winget tracks
    (source winget / msstore) that `winget list` shows with no newer version. untracked:
    winget list's entries it can't compare (installed by their own setup, or Store listings
    of desktop apps, which update themselves), for deep_search_programs."""
    outdated, note = check_programs()
    current, untracked = [], []
    try:
        rc, out, err = run_cmd(["winget", "list", "--accept-source-agreements"], timeout=300)
        items, saw = parse_winget_table(out)
        waiting = {r["id"].lower() for r in outdated if r["id"]}
        for it in items:
            src = (it.get("source") or "").strip().lower()
            if it["truncated"] or it["id"].lower() in waiting:
                continue
            if src == "msstore" and it["id"].upper().startswith("XP") and not it["available"].strip():
                untracked.append(it)          # a desktop app listed in the Store: the Store doesn't update it
            elif src in ("winget", "msstore") and not it["available"].strip():
                current.append(make_row(it["name"], it["installed"], "", "ok", it["id"]))
            elif not src and it["id"].upper().startswith("ARP\\"):
                untracked.append(it)
        if not saw:
            note += " Couldn't read the list of up-to-date programs."
    except Exception as exc:
        note += f" Couldn't read the list of up-to-date programs ({exc})."
    current.sort(key=lambda r: r["name"].lower())
    return outdated, current, note, untracked


# ---- deeper search: programs winget can't compare ------------------------------------------
DEEP_SKIP_RE = re.compile(r"^(steam app \d+|microsoft (visual c\+\+|\.net|windows|edge webview|update health)|"
                          r"update for|security update|hotfix|windows driver package)", re.I)
CHOCO_SEARCH = ("https://community.chocolatey.org/api/v2/Search()?searchTerm={q}"
                "&targetFramework=''&includePrerelease=false&$top=8")


def clean_app_name(name):
    """'Foo Bar 2.3.1 (x64)' -> 'Foo Bar': what a catalog would call it."""
    n = re.sub(r"[\(\[]?\b(x64|x86|amd64|arm64|64-bit|32-bit|64 bit|32 bit)\b[\)\]]?", " ", name or "", flags=re.I)
    n = re.sub(r"\s+v?\d+(\.\d+)+\S*\s*$", "", n.strip())
    return re.sub(r"\s{2,}", " ", n).strip(" -\u2013")


def _has_version(v):
    return bool(re.search(r"\d", v or "")) and (v or "").strip().lower() not in ("unknown", "-")


def _deep_cache_path():
    base = os.path.dirname(settings_path() or os.path.join(tempfile.gettempdir(), "x"))
    return os.path.join(base, "deep-search.json")


def _winget_by_name(name):
    """A winget package whose name is exactly this one: (id, version, name) or None.
    winget sometimes fails outright when several searches run at once (0x8A150001, no output):
    that is retried, and raises RuntimeError if it keeps failing, so it's never taken (or
    cached) as "not found"."""
    rc = out = ""
    for attempt in range(4):
        rc, out, err = run_cmd(["winget", "search", "--name", name, "--source", "winget",
                                "--accept-source-agreements", "--disable-interactivity"], timeout=90)
        if u32(rc) in (0, 0x8A150014) or re.search(r"No package found", out or "", re.I):   # 14: none found
            break
        time.sleep(0.4 + attempt * 0.8)
    else:
        raise RuntimeError(f"winget search failed ({u32(rc):#010x})")
    items, _saw = parse_winget_table(out, min_cols=3)
    want = _norm_app(name)
    for it in items:
        if _norm_app(it["name"]) == want and _has_version(it["installed"]) and not it["truncated"]:
            return it["id"], it["installed"], it["name"]
    return None


def _same_maker(publisher, other):
    """Does a catalog entry's maker (winget id prefix, Chocolatey authors) match the program's
    publisher? Generic names ("Nexus") are shared by different products, so a name alone is
    never enough."""
    a = {w for w in _norm_app(publisher).split() if len(w) > 2 and w not in
         ("inc", "llc", "ltd", "gmbh", "corp", "corporation", "the", "software", "technologies", "co")}
    b = _norm_app(re.sub(r"(?<=[a-z])(?=[A-Z])", " ", other or "")).split() + _norm_app(other).split()
    joined = _norm_app(other).replace(" ", "")
    return bool(a) and any(w in b or w in joined for w in a)


def _choco_by_name(name):
    """Chocolatey's newest package of exactly this name: (version, project page) or None.
    Raises RuntimeError when Chocolatey asks us to slow down."""
    url = CHOCO_SEARCH.format(q=urllib.parse.quote("'" + name.replace("'", "") + "'"))
    req = urllib.request.Request(url, headers={"User-Agent": "PRO-Driver-Updater"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            xml = r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        if e.code == 429:
            raise RuntimeError("Chocolatey rate limit")
        return None
    want = _norm_app(name)
    for entry in re.findall(r"<entry>.*?</entry>", xml, re.S):
        def g(tag):
            m = re.search(r"<d:" + tag + r"[^>]*>([^<]*)</d:" + tag + ">", entry)
            return m.group(1) if m else ""
        if _norm_app(g("Title")) == want and g("IsLatestVersion") == "true":
            return g("Version"), g("ProjectUrl"), g("Authors")
    return None


def deep_search_programs(untracked, progs=(), progress=None, cancel=None, workers=3, cache_hours=20):
    """Look up the programs winget can't compare in winget's catalog by name, then on
    Chocolatey. Returns (outdated rows, unchecked rows). A program found newer on winget can
    be updated with `winget install` (same package, installed over it); one found only on
    Chocolatey gets its maker's page. The rest come back unchecked (status "untracked").
    A catalog entry only counts when its maker matches the program's publisher (progs: from
    read_installed_programs). Results are cached for cache_hours (deep-search.json next to
    the settings)."""
    pubs = {}
    for e in progs or ():
        pubs.setdefault(_norm_app(e.get("name")), e.get("publisher") or "")
    import concurrent.futures
    try:
        with open(_deep_cache_path(), encoding="utf-8") as f:
            cache = json.load(f)
        if not isinstance(cache, dict):
            cache = {}
    except Exception:
        cache = {}
    now, ttl = time.time(), cache_hours * 3600
    jobs, seen = [], {}
    for it in untracked:
        if DEEP_SKIP_RE.search(it["name"]):
            continue
        clean = clean_app_name(it["name"])
        if len(_norm_app(clean)) < 3:
            continue
        seen.setdefault(_norm_app(clean), []).append(it)
        if len(seen[_norm_app(clean)]) == 1:
            jobs.append(clean)
    choco_ok = [True]
    results = {}
    todo = []
    for clean in jobs:
        hit = cache.get(clean)
        if isinstance(hit, dict) and now - hit.get("t", 0) < ttl:
            results[clean] = hit
        else:
            todo.append(clean)
    done = [len(jobs) - len(todo)]

    def tick():
        done[0] += 1
        if progress:
            progress(min(done[0], len(jobs)), len(jobs))

    def on_winget(clean):
        res: "dict[str, typing.Any]" = {"t": now}
        try:
            w = _winget_by_name(clean)
            if w:
                res["winget"] = list(w)
        except Exception:
            res = {}                                     # failed: not "not found", nothing cached
        return clean, res

    def on_choco(clean):
        res = results[clean]
        if not choco_ok[0]:
            res.pop("t", None)                           # not looked up: don't cache it
            return
        try:
            ch = _choco_by_name(clean)
            if ch:
                res["choco"] = list(ch)
        except Exception:
            choco_ok[0] = False                          # rate-limited or offline: winget only from here on
            res.pop("t", None)

    # winget's own searches clash when many run at once, so few at a time; Chocolatey is a
    # web service and takes more. Each finished program counts once.
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(on_winget, c) for c in todo]
        for fut in concurrent.futures.as_completed(futs):
            if cancel is not None and cancel.is_set():
                for f2 in futs:
                    f2.cancel()
                return [], []
            clean, res = fut.result()
            results[clean] = res
            if res.get("winget") or not res:
                tick()
    need = [c for c in todo if results[c].get("t") and not results[c].get("winget")]
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
        futs = [ex.submit(on_choco, c) for c in need]
        for fut in concurrent.futures.as_completed(futs):
            if cancel is not None and cancel.is_set():
                for f2 in futs:
                    f2.cancel()
                return [], []
            tick()
    for c in todo:
        if results[c].get("t"):
            cache[c] = results[c]
    try:
        cache = {k: v for k, v in cache.items() if isinstance(v, dict) and now - v.get("t", 0) < ttl}
        with open(_deep_cache_path(), "w", encoding="utf-8") as f:
            json.dump(cache, f)
    except Exception:
        pass

    outdated, unchecked = [], []
    for norm, its in seen.items():
        it = its[0]
        clean = clean_app_name(it["name"])
        res: "dict[str, typing.Any]" = results.get(clean) or {}
        have = it["installed"]
        pub = pubs.get(_norm_app(it["name"])) or pubs.get(norm) or ""
        if res.get("winget") and not _same_maker(pub, res["winget"][0].split(".")[0]):
            res = dict(res, winget=None, other=res["winget"][2])
        if res.get("choco") and not _same_maker(pub, (res["choco"] + ["", ""])[2]):
            res = dict(res, choco=None)
        row = None
        if res.get("winget") and _has_version(have):
            wid, ver, wname = res["winget"]
            if vkey(ver) > vkey(have):
                row = make_row(it["name"], have, ver, "update", wid,
                               f"Found on winget as {wname}; updating installs its newest version over this one.",
                               cmd=["winget", "install", "--id", wid, "--exact", "--silent",
                                    "--accept-package-agreements", "--accept-source-agreements",
                                    "--disable-interactivity"], selectable=True)
        elif res.get("choco") and _has_version(have):
            ver, page = res["choco"][:2]
            if vkey(ver) > vkey(have):
                row = make_row(it["name"], have, ver, "manual", "",
                               "A newer version is listed on Chocolatey. Get it from the maker's site.",
                               url=page)
        if row is not None:
            row["found"] = "winget" if res.get("winget") else "chocolatey"
            outdated.append(row)
        else:
            known = res.get("winget") or res.get("choco")
            listed = (known[1] if res.get("winget") else known[0]) if known else ""
            unchecked.append(make_row(it["name"], have, "", "untracked", "",
                                      f"The newest version listed in a catalog is {listed}, not newer than yours. "
                                      "It may update itself; its maker's site has the latest." if known else
                                      "Not in winget's or Chocolatey's catalog, so it can't be compared. "
                                      "It may update itself; its maker's site has the latest."))
    return outdated, unchecked


def _norm_app(name):
    return re.sub(r"[^a-z0-9]+", " ", (name or "").lower()).strip()


def match_installed(rows, progs):
    """Attach publisher + icon reference from the registry entry that matches each row's name."""
    exact = {}
    for e in progs:
        exact.setdefault(_norm_app(e["name"]), e)
    keys = sorted(exact, key=len, reverse=True)
    for r in rows:
        n = _norm_app(r["name"])
        e = exact.get(n)
        if e is None and len(n) >= 5:
            e = next((exact[k] for k in keys if len(k) >= 5 and (k.startswith(n) or n.startswith(k))), None)
        pub = (e or {}).get("publisher", "") or ""
        if not pub and r.get("id") and "." in r["id"] and "\\" not in r["id"]:
            pub = r["id"].split(".")[0]                   # winget ids start with the publisher
        r["publisher"] = pub
        r["icon_ref"] = (e or {}).get("icon", "")
        r["date"] = (e or {}).get("date", "") or ""
        r["size_kb"] = (e or {}).get("size_kb", 0) or 0
        r["site"] = r.get("site") or (e or {}).get("site", "") or ""
        r["key"] = f"{r.get('id') or ''}|{r['name']}"
    return rows


def run_winget_upgrade(pkg_id, log, progress=None):
    """Upgrade one package with winget, streaming its useful output lines to the log.
    progress(phase, fraction): see stream_command."""
    return stream_command(["winget", "upgrade", "--id", pkg_id, "--exact", "--silent",
                           "--accept-package-agreements", "--accept-source-agreements"], log, progress=progress)


_SIZE_UNITS = {"B": 1, "KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3}


def winget_progress(line):
    """What one line of winget's output says about how far it has got: (phase, fraction)
    with phase 'download' or 'install' ('' = the phase it was in) and fraction 0..1 (None
    when it can't tell), or None when the line says nothing about it."""
    m = re.search(r"([\d.]+)\s*(B|KB|MB|GB)\s*/\s*([\d.]+)\s*(B|KB|MB|GB)", line)
    if m:                                           # a download bar: "12.0 MB / 30.0 MB"
        try:
            got = float(m.group(1)) * _SIZE_UNITS[m.group(2)]
            full = float(m.group(3)) * _SIZE_UNITS[m.group(4)]
        except ValueError:
            return None
        return "download", (max(0.0, min(1.0, got / full)) if full > 0 else None)
    low = line.lower()
    if low.startswith("downloading"):
        return "download", 0.0
    if "starting package install" in low or low.startswith("installing"):
        return "install", None
    if "successfully installed" in low:
        return "install", 1.0
    m = re.search(r"(\d{1,3})\s*%", line)
    if m and any(ch in line for ch in "█▒"):
        return "", min(1.0, int(m.group(1)) / 100.0)     # a bar with a percentage
    return None


def stream_command(args, log, timeout=1800, progress=None):
    """Run a command, sending its output lines to the log. Returns the exit code.
    progress(phase, fraction), if given, hears how far a winget download or install has got
    (see winget_progress)."""
    proc = subprocess.Popen(
        args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
        encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW)
    killer = threading.Timer(timeout, proc.kill)  # never hang forever
    killer.start()
    try:
        for raw in proc.stdout:
            for line in raw.replace("\r", "\n").splitlines():
                line = line.strip()
                if progress is not None and line:
                    got = winget_progress(line)
                    if got is not None:
                        try:
                            progress(*got)
                        except Exception:
                            pass
                if (not line or re.fullmatch(r"[-\\|/\s]+", line)
                        or any(ch in line for ch in "\u2588\u2592\u2501\u2578\u257a")):
                    continue            # blank lines, spinners and progress bars
                log("   " + line)
        return proc.wait()
    finally:
        killer.cancel()


# ---- Python -----------------------------------------------------------------
def get_installed_pythons():
    """[(version, path)] from the 'py' launcher plus the interpreter running this app."""
    found, seen = [], set()
    probe = ("import sys;v=sys.version_info;"
             "print('%d.%d.%d'%v[:3]+('' if v.releaselevel=='final' else '-'+v.releaselevel))")

    def add(path):
        key = os.path.normcase(os.path.abspath(path))
        if key in seen or not os.path.isfile(path):
            return
        seen.add(key)
        try:
            rc, out, _ = run_cmd([path, "-c", probe], timeout=30)
        except Exception:
            return
        v = out.strip().splitlines()[-1].strip() if out.strip() else ""
        if rc == 0 and re.fullmatch(r"\d+\.\d+\.\d+(-\w+)?", v):
            found.append((v, path))

    try:
        _rc, out, _ = run_cmd(["py", "-0p"], timeout=30)
        for line in out.splitlines():
            m = re.match(r"^\s*-\S+\s+\*?\s*([A-Za-z]:\\.*?\.exe)\s*$", line)
            if m:
                add(m.group(1))
    except (OSError, subprocess.TimeoutExpired):
        pass
    if not getattr(sys, "frozen", False):
        add(sys.executable)     # packaged: sys.executable is this app, not a Python
    for name in ("python", "python3"):
        on_path = shutil.which(name)
        if on_path:
            add(on_path)
    return found


PIP_JSON_URL = "https://pypi.org/pypi/pip/json"
PIP_PAGE_URL = "https://pypi.org/project/pip/"


def get_pip_version(py_path):
    """pip's version for one Python, or None if pip is not installed there."""
    try:
        rc, out, _ = run_cmd([py_path, "-m", "pip", "--version", "--disable-pip-version-check"],
                             timeout=60)
    except (OSError, subprocess.TimeoutExpired):
        return None
    m = re.match(r"\s*pip (\d+(?:\.\d+)*)", out)
    return m.group(1) if (rc == 0 and m) else None


def fetch_pip_releases():
    """Stable, non-yanked pip releases from PyPI, oldest first:
    [(sort_key, version, (min_python_major, min_python_minor))]."""
    data = http_get_json([PIP_JSON_URL], timeout=45)
    out = []
    for ver, files in (data.get("releases") or {}).items():
        if not re.fullmatch(r"\d+(?:\.\d+)*", ver) or not files:
            continue                                    # pre-release or empty
        if all(f.get("yanked") for f in files):
            continue                                    # withdrawn by the pip team
        spec = next((f.get("requires_python") for f in files if f.get("requires_python")), "") or ""
        m = re.search(r">=\s*(\d+)\.(\d+)", spec)
        out.append((vkey(ver, 4), ver, (int(m.group(1)), int(m.group(2))) if m else (0, 0)))
    if not out:
        raise RuntimeError("PyPI returned no pip releases")
    return sorted(out)


def latest_pip_for(releases, py_mm):
    """Newest pip that a Python (major, minor) can run.
    Returns (that_version_or_None, newest_overall_version, newest_overall_min_python)."""
    newest = releases[-1]
    for _key, ver, min_py in reversed(releases):
        if min_py <= py_mm:
            return ver, newest[1], newest[2]
    return None, newest[1], newest[2]


def check_python():
    pys = get_installed_pythons()
    data = http_get_json([PYTHON_RELEASES_URL])
    cycles = {str(e.get("cycle")): e for e in data if isinstance(e, dict)}
    today = datetime.date.today().isoformat()

    def is_eol(e):
        v = e.get("eol")
        return v is True or (isinstance(v, str) and v <= today)

    rows, have = [], set()
    for v, path in pys:
        base = v.split("-")[0]
        maj, mino, _patch = base.split(".")
        cycle = f"{maj}.{mino}"
        have.add(cycle)
        e = cycles.get(cycle)
        wid = f"Python.Python.{cycle}"
        note = f"Location: {path}"
        if os.path.normcase(path) == os.path.normcase(sys.executable):
            note += " (this is the Python running this app)"
        if "-" in v:
            rows.append(make_row(f"Python {v}", v, "", "info", wid,
                                 note + ". Pre-release build, not compared."))
            continue
        if not e:
            rows.append(make_row(f"Python {v}", v, "", "unknown", wid,
                                 note + f". Series {cycle} is not in the release list."))
            continue
        latest = str(e.get("latest") or "")
        url = (f"https://www.python.org/downloads/release/python-{latest.replace('.', '')}/"
               if latest else PYTHON_DOWNLOADS_URL)
        if latest and vkey(latest, 3) > vkey(v, 3):
            status = "update"
        elif is_eol(e):
            status, note = "eol", note + ". This series no longer receives security fixes."
        else:
            status = "ok"
        rows.append(make_row(f"Python {v}", v, latest, status, wid, note, url))

    # pip, one row per Python. A PyPI problem only affects these rows, never the Python rows.
    try:
        releases, pip_err = fetch_pip_releases(), None
    except Exception as e:
        releases, pip_err = None, str(e)
    for v, path in pys:
        maj, mino, _patch = v.split("-")[0].split(".")
        name, where = f"pip (Python {v})", f"Location: {path}. "
        current = get_pip_version(path)
        if current is None:
            rows.append(make_row(name, "not installed", "", "info", "pip (PyPI)",
                                 where + "pip was not found for this Python. To add it, run:  "
                                 f'"{path}" -m ensurepip --upgrade', PIP_PAGE_URL))
            continue
        if releases is None:
            rows.append(make_row(name, current, "", "unknown", "pip (PyPI)",
                                 where + f"Couldn't read PyPI ({pip_err}). Check by hand with:  "
                                 f'"{path}" -m pip install --upgrade pip', PIP_PAGE_URL))
            continue
        latest, newest, newest_min = latest_pip_for(releases, (int(maj), int(mino)))
        if latest is None:
            rows.append(make_row(name, current, "", "unknown", "pip (PyPI)",
                                 where + "No pip release on PyPI supports this Python.", PIP_PAGE_URL))
            continue
        note = where + f'Updates pip for this Python with:  "{path}" -m pip install --upgrade pip.'
        if vkey(newest, 4) > vkey(latest, 4):
            note += (f" Newest pip overall is {newest}, but it needs Python "
                     f"{newest_min[0]}.{newest_min[1]} or newer.")
        if vkey(latest, 4) > vkey(current, 4):
            rows.append(make_row(name, current, latest, "update", "pip (PyPI)", note, PIP_PAGE_URL,
                                 selectable=True,
                                 cmd=[path, "-m", "pip", "install", "--upgrade",
                                      "--disable-pip-version-check", "--no-input",
                                      "--progress-bar", "off", "pip"]))
        else:
            rows.append(make_row(name, current, latest, "ok", "pip (PyPI)", note, PIP_PAGE_URL))

    newest = None
    for e in sorted((e for e in data if isinstance(e, dict) and not is_eol(e)),
                    key=lambda e: vkey(str(e.get("cycle")), 2), reverse=True):
        newest = e
        break
    if newest and str(newest.get("cycle")) not in have:
        cyc, latest = str(newest.get("cycle")), str(newest.get("latest") or "")
        rows.append(make_row(
            f"Python {cyc} (newest series)", "not installed", latest, "info",
            f"Python.Python.{cyc}",
            "A new series installs side by side and does not replace your current Python.",
            f"https://www.python.org/downloads/release/python-{latest.replace('.', '')}/",
            selectable=False))
    note = ("Patch updates (for example 3.12.1 to 3.12.8) replace the old patch. "
            "A new series (for example 3.14) installs alongside your current one. "
            "pip rows update pip itself for that one Python.")
    if not pys:
        note = "No Python installation was found through the 'py' launcher."
    return rows, note


# ---- .NET -------------------------------------------------------------------
RUNTIME_RE = re.compile(r"^(Microsoft\.[\w.]+)\s+(\d+\.\d+\.\d+(?:-[\w.]+)?)\s+\[(.+)\]\s*$")
SDK_RE = re.compile(r"^(\d+\.\d+\.\d+(?:-[\w.]+)?)\s+\[(.+)\]\s*$")
DOTNET_RUNTIMES = {
    "Microsoft.NETCore.App": (".NET Runtime", "Microsoft.DotNet.Runtime"),
    "Microsoft.AspNetCore.App": ("ASP.NET Core Runtime", "Microsoft.DotNet.AspNetCore"),
    "Microsoft.WindowsDesktop.App": (".NET Desktop Runtime", "Microsoft.DotNet.DesktopRuntime"),
}


def parse_dotnet_lists(runtimes_text, sdks_text):
    runtimes = [m.groups() for m in map(RUNTIME_RE.match, runtimes_text.splitlines()) if m]
    sdks = [m.groups() for m in map(SDK_RE.match, sdks_text.splitlines()) if m]
    return runtimes, sdks


def dotnet_winget_id(base, major, minor):
    return f"{base}.{major}" if major >= 5 else f"{base}.{major}_{minor}"


def check_dotnet():
    exe, rt_out = None, ""
    for cand in ("dotnet", os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"),
                                        "dotnet", "dotnet.exe")):
        try:
            rc, out, _ = run_cmd([cand, "--list-runtimes"], timeout=60)
            if rc == 0:
                exe, rt_out = cand, out
                break
        except (OSError, subprocess.TimeoutExpired):
            continue
    if not exe:
        return [], ".NET was not found on this PC (no 'dotnet' command)."
    try:
        _rc, sdk_out, _ = run_cmd([exe, "--list-sdks"], timeout=60)
    except (OSError, subprocess.TimeoutExpired):
        sdk_out = ""
    runtimes, sdks = parse_dotnet_lists(rt_out, sdk_out)

    index = http_get_json(DOTNET_INDEX_URLS).get("releases-index") or []
    channels = {str(e.get("channel-version")): e for e in index if isinstance(e, dict)}
    today = datetime.date.today().isoformat()

    def eol(e):
        d = e.get("eol-date")
        return e.get("support-phase") == "eol" or (isinstance(d, str) and d <= today)

    best = {}  # newest installed build per (kind, major, minor)
    for name, ver, loc in runtimes:
        if name not in DOTNET_RUNTIMES:
            continue
        mj, mn = vkey(ver, 3)[:2]
        key = (name, mj, mn)
        if key not in best or vkey(ver, 3) > vkey(best[key][0], 3):
            best[key] = (ver, loc)
    for ver, loc in sdks:
        mj, mn = vkey(ver, 3)[:2]
        key = ("SDK", mj, mn)
        if key not in best or vkey(ver, 3) > vkey(best[key][0], 3):
            best[key] = (ver, loc)

    rows = []
    for (kind, mj, mn), (ver, loc) in sorted(best.items(), key=lambda kv: (kv[0][0], -kv[0][1], -kv[0][2])):
        channel = f"{mj}.{mn}"
        e = channels.get(channel)
        if kind == "SDK":
            label, base, field = ".NET SDK", "Microsoft.DotNet.SDK", "latest-sdk"
        else:
            label, base = DOTNET_RUNTIMES[kind]
            field = "latest-runtime"
        wid = dotnet_winget_id(base, mj, mn)
        name = f"{label} {channel}"
        note = f"Installed at: {loc}"
        if "-" in ver:
            rows.append(make_row(name, ver, "", "info", wid, note + ". Preview build, not compared."))
            continue
        if not e or not e.get(field):
            rows.append(make_row(name, ver, "", "unknown", wid,
                                 note + f". Channel {channel} is not in Microsoft's release list."))
            continue
        latest = str(e[field])
        if kind == "SDK" and vkey(latest, 3)[2] // 100 != vkey(ver, 3)[2] // 100:
            rows.append(make_row(name, ver, latest, "info", wid,
                                 note + ". An older SDK feature band; the latest band is "
                                 f"{latest}. Updating installs the newest band alongside it.",
                                 DOTNET_DOWNLOADS_URL, selectable=False))
            continue
        if vkey(latest, 3) > vkey(ver, 3):
            status = "update"
        elif eol(e):
            status, note = "eol", note + ". This .NET version is out of support."
        else:
            status = "ok"
        rows.append(make_row(name, ver, latest, status, wid, note,
                             f"{DOTNET_DOWNLOADS_URL}/{channel}"))

    note = "Older patch versions installed next to a newer one are safe to leave."
    for e in index:
        if isinstance(e, dict) and e.get("support-phase") in ("active", "maintenance"):
            note = (f"Newest supported .NET: {e.get('channel-version')} "
                    f"({str(e.get('release-type', '')).upper()}), runtime "
                    f"{e.get('latest-runtime', '?')}, SDK {e.get('latest-sdk', '?')}. " + note)
            break
    if not rows:
        note = "No .NET runtimes or SDKs were found."
    return rows, note


# ---- Visual C++ Redistributable ----------------------------------------------
VC_PS = r"""
$r = New-Object System.Collections.ArrayList
foreach ($view in 'Registry64','Registry32') {
  $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
  $k = $base.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')
  if ($k) {
    foreach ($n in $k.GetSubKeyNames()) {
      $s = $k.OpenSubKey($n)
      if ($s) {
        $dn = $s.GetValue('DisplayName')
        if ($dn -and $dn -match 'Visual C\+\+.*Redistributable') {
          [void]$r.Add([pscustomobject]@{DisplayName=[string]$dn; DisplayVersion=[string]$s.GetValue('DisplayVersion')})
        }
      }
    }
  }
}
ConvertTo-Json -InputObject @($r) -Compress
"""


def get_installed_vcredists():
    rc, out, err = run_cmd(["powershell", "-NoProfile", "-NonInteractive",
                            "-ExecutionPolicy", "Bypass", "-Command", VC_PS], timeout=120)
    out = out.strip()
    if not out:
        if rc != 0:
            raise RuntimeError(err.strip() or "PowerShell failed")
        return []
    data = json.loads(out)
    return [data] if isinstance(data, dict) else data


def classify_vcredist(name, version):
    """Return (family, arch): family '2015+' covers 2015/2017/2019/2022/v14."""
    low = name.lower()
    arch = "arm64" if "arm64" in low else "x64" if "x64" in low else "x86" if "x86" in low else None
    if version.startswith("14.") or re.search(r"v14|2015|2017|2019|2022", name):
        return "2015+", arch
    m = re.search(r"(2005|2008|2010|2012|2013)", name)
    return (m.group(1) if m else None), arch


def winget_latest_version(pkg_id):
    try:
        _rc, out, _ = run_cmd(["winget", "show", "--id", pkg_id, "--exact",
                               "--accept-source-agreements"], timeout=90)
    except (OSError, subprocess.TimeoutExpired):
        return None
    m = re.search(r"^\s*Version:\s*(\S+)", out, re.M)
    return m.group(1) if m else None


def check_vcredist():
    entries = get_installed_vcredists()
    have_winget = winget_available()
    latest_cache, rows, seen = {}, [], set()
    for e in sorted(entries, key=lambda e: (e.get("DisplayName") or "")):
        name = (e.get("DisplayName") or "").strip()
        ver = (e.get("DisplayVersion") or "").strip()
        if (not name or name in seen
                or re.search(r"Minimum Runtime|Additional Runtime", name, re.I)):
            continue
        seen.add(name)
        fam, arch = classify_vcredist(name, ver)
        wid = f"Microsoft.VCRedist.{fam}.{arch}" if fam and arch else ""
        url = (f"https://aka.ms/vs/17/release/vc_redist.{arch}.exe"
               if fam == "2015+" and arch else VCREDIST_PAGE_URL)
        latest = None
        if wid and have_winget:
            if wid not in latest_cache:
                latest_cache[wid] = winget_latest_version(wid)
            latest = latest_cache[wid]
        if not wid:
            rows.append(make_row(name, ver, "", "unknown", "", "Could not work out which package this is."))
        elif not latest:
            rows.append(make_row(name, ver, "", "unknown", wid,
                                 "Could not read the latest version from winget. "
                                 "Use 'Open download page' to check by hand.", url))
        elif vkey(latest, 4) > vkey(ver, 4):
            rows.append(make_row(name, ver, latest, "update", wid,
                                 "One 2015-2022 package replaces every older 14.x build." if fam == "2015+" else "", url))
        else:
            rows.append(make_row(name, ver, latest, "ok", wid, "", url))
    note = ("The 2015-2022 (v14) package covers 2015, 2017, 2019 and 2022. Apps need the older "
            "2005-2013 packages only if they were built with them, so keep any you see.")
    if not rows:
        note = "No Visual C++ Redistributable packages were found."
    if not have_winget:
        note += " winget was not found, so latest versions could not be checked."
    return rows, note


def package_tab_specs():
    """Looked up at call time so tests can swap the checker functions."""
    return [
        dict(title="Programs", checker=check_programs,
             blurb="Installed programs that have a newer version available through Windows "
                   "Package Manager (winget). Tick the ones you want to update."),
        dict(title="Python", checker=check_python, default_url=PYTHON_DOWNLOADS_URL,
             url_label="Open python.org",
             blurb="Every Python found on this PC, compared with the newest release of its "
                   "series, plus the pip version inside each one."),
        dict(title=".NET", checker=check_dotnet, default_url=DOTNET_DOWNLOADS_URL,
             url_label="Open .NET downloads",
             blurb="Installed .NET runtimes and SDKs, compared with Microsoft's latest releases."),
        dict(title="VC++", checker=check_vcredist, default_url=VCREDIST_PAGE_URL,
             url_label="Open Microsoft page",
             blurb="Installed Microsoft Visual C++ Redistributable packages, compared with the "
                   "latest supported versions."),
    ]


# --------------------------------------------------------------------------
# System / browser cleaner (backend)
# --------------------------------------------------------------------------
import stat as _stat

TEMP_MIN_AGE = 24 * 3600        # temp files touched in the last 24 h are left alone
REPARSE_POINT = 0x400           # Windows junction / symlink attribute

CLEAN_TARGETS = [
    {"id": "temp", "label": "System temp files", "default": True, "cookies": False,
     "desc": "User and Windows temp folders (files older than 24 hours)"},
    {"id": "chrome_cache", "label": "Chrome cache", "default": True, "cookies": False,
     "desc": "Cached pages, scripts and images"},
    {"id": "edge_cache", "label": "Edge cache", "default": True, "cookies": False,
     "desc": "Cached pages, scripts and images"},
    {"id": "wer", "label": "Error reports", "default": True, "cookies": False,
     "desc": "Windows Error Reporting files"},
    {"id": "dumps", "label": "Crash dumps", "default": False, "cookies": False,
     "desc": "Memory dumps saved when something crashed"},
    {"id": "recycle", "label": "Recycle Bin", "default": False, "cookies": False,
     "desc": "Permanently empties the Recycle Bin on all drives"},
    {"id": "chrome_cookies", "label": "Chrome cookies", "default": False, "cookies": True,
     "desc": "You will be logged out of websites"},
    {"id": "edge_cookies", "label": "Edge cookies", "default": False, "cookies": True,
     "desc": "You will be logged out of websites"},
    {"id": "dev_caches", "label": "Developer caches", "default": False, "cookies": False,
     "desc": "Download caches of npm, Yarn, pip, uv, NuGet, Gradle, Go and Cargo"},
]


def dev_cache_dirs():
    """[(label, folder)] of developer tools' download caches: each tool fills its own again when
    it next needs a package. Projects and installed packages are never in these folders."""
    la, ra, home = os.environ.get("LOCALAPPDATA", ""), os.environ.get("APPDATA", ""), os.path.expanduser("~")
    out = [("npm cache", os.path.join(la, "npm-cache")), ("npm cache", os.path.join(ra, "npm-cache")),
           ("Yarn cache", os.path.join(la, "Yarn", "Cache")), ("pip cache", os.path.join(la, "pip", "Cache")),
           ("uv cache", os.path.join(la, "uv", "cache")), ("NuGet HTTP cache", os.path.join(la, "NuGet", "v3-cache")),
           ("NuGet plugins cache", os.path.join(la, "NuGet", "plugins-cache")),
           ("Gradle caches", os.path.join(home, ".gradle", "caches")), ("Go build cache", os.path.join(la, "go-build")),
           ("Cargo download cache", os.path.join(home, ".cargo", "registry", "cache")),
           ("Composer cache", os.path.join(la, "Composer"))]
    seen, keep = set(), []
    for label, path in out:
        key = os.path.normcase(path)
        if path and key not in seen and os.path.isdir(path) and not os.path.islink(path):
            seen.add(key)
            keep.append((label, path))
    return keep
PROCESS_FOR = {"chrome_cache": "chrome.exe", "chrome_cookies": "chrome.exe",
               "edge_cache": "msedge.exe", "edge_cookies": "msedge.exe"}


def fmt_mb(n):
    return f"{n / 1048576:,.2f} MB"


def _safe_dir(path, temp_like=False):
    """Never touch a drive root, a very shallow folder, or (for temp) a folder not named temp/tmp."""
    try:
        real = os.path.realpath(path)
        if not os.path.isdir(real):
            return False
        parts = [x for x in os.path.normpath(real).replace("\\", "/").split("/") if x and not x.endswith(":")]
        if len(parts) < 2:
            return False
        if temp_like and os.path.basename(real).lower() not in ("temp", "tmp"):
            return False
        return True
    except OSError:
        return False


def temp_roots():
    cands = [tempfile.gettempdir(), os.environ.get("TEMP", ""), os.environ.get("TMP", ""),
             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Temp") if os.environ.get("LOCALAPPDATA") else "",
             os.path.join(os.environ.get("SystemRoot", ""), "Temp") if os.environ.get("SystemRoot") else ""]
    out, seen = [], set()
    for c in cands:
        if not c or not _safe_dir(c, temp_like=True):
            continue
        key = os.path.normcase(os.path.realpath(c))
        if key not in seen:
            seen.add(key)
            out.append(c)
    return out


def chromium_profiles(user_data):
    out = []
    try:
        names = os.listdir(user_data)
    except OSError:
        return out
    for n in sorted(names):
        if n == "Default" or n == "Guest Profile" or re.fullmatch(r"Profile \d+", n):
            full = os.path.join(user_data, n)
            if os.path.isdir(full):
                out.append(full)
    return out


def browser_user_data(browser):
    base = os.environ.get("LOCALAPPDATA", "")
    if not base:
        return ""
    return (os.path.join(base, "Google", "Chrome", "User Data") if browser == "chrome"
            else os.path.join(base, "Microsoft", "Edge", "User Data"))


def target_paths(tid):
    """Folders/files a target covers (only ones that exist)."""
    if tid == "temp":
        return temp_roots()
    if tid.startswith(("chrome_", "edge_")):
        browser, kind = tid.split("_", 1)
        paths = []
        for prof in chromium_profiles(browser_user_data(browser)):
            if kind == "cache":
                names = [("Cache",), ("Code Cache",), ("GPUCache",)]
            else:
                names = [("Network", "Cookies"), ("Network", "Cookies-journal"),
                         ("Cookies",), ("Cookies-journal",)]
            for n in names:
                full = os.path.join(prof, *n)
                if os.path.exists(full):
                    paths.append(full)
        return paths
    return []


def walk_clean(root, delete, min_age=None, stats=None):
    """Measure (delete=False) or delete (delete=True) everything under root.
    Never follows links/junctions, never removes `root` itself, and never raises:
    files that are locked or denied are counted in stats['skipped'] and left alone."""
    if stats is None:
        stats = {}
    for k in ("bytes", "files", "skipped", "recent"):
        stats.setdefault(k, 0)
    stats.setdefault("errors", [])
    cutoff = time.time() - min_age if min_age else None

    def note(path, exc):
        stats["skipped"] += 1
        if len(stats["errors"]) < 5:
            stats["errors"].append(f"{path}: {type(exc).__name__}")

    def handle_file(path, st, is_link):
        """Returns True if the file is gone / would be removed."""
        if cutoff is not None and st.st_mtime > cutoff:
            stats["recent"] += 1
            return False
        size = 0 if is_link else st.st_size
        if not delete:
            stats["bytes"] += size
            stats["files"] += 1
            return True
        try:
            try:
                os.unlink(path)
            except PermissionError:
                if is_link:                         # Windows directory symlink: needs rmdir
                    os.rmdir(path)
                else:
                    os.chmod(path, _stat.S_IWRITE)  # read-only file: clear flag, retry once
                    os.unlink(path)
        except Exception as exc:                    # locked / in use / denied
            note(path, exc)
            return False
        stats["bytes"] += size
        stats["files"] += 1
        return True

    def visit(d, top):
        try:
            entries = list(os.scandir(d))
        except Exception as exc:
            note(d, exc)
            return False
        emptied = True
        for e in entries:
            try:
                st = e.stat(follow_symlinks=False)
                link = e.is_symlink() or bool(getattr(st, "st_file_attributes", 0) & REPARSE_POINT)
                if e.is_dir(follow_symlinks=False) and not link:
                    if not visit(e.path, False):
                        emptied = False
                elif link and e.is_dir(follow_symlinks=False):
                    # directory link: remove only the link itself, never what it points to
                    if delete:
                        try:
                            os.rmdir(e.path)
                        except Exception as exc:
                            note(e.path, exc)
                            emptied = False
                else:
                    if not handle_file(e.path, st, link):
                        emptied = False
            except Exception as exc:
                note(e.path, exc)
                emptied = False
        if delete and not top and emptied:
            try:
                os.rmdir(d)
            except Exception:
                emptied = False
        return emptied

    try:
        if os.path.islink(root):
            return stats
        if os.path.isdir(root):
            visit(root, True)
        elif os.path.isfile(root):
            handle_file(root, os.stat(root), False)
    except Exception as exc:
        note(root, exc)
    return stats


class _SHQUERYRBINFO(ctypes.Structure):
    _pack_ = 1
    _fields_ = [("cbSize", ctypes.c_ulong), ("i64Size", ctypes.c_longlong),
                ("i64NumItems", ctypes.c_longlong)]


def recycle_info():
    """(bytes, items) in the Recycle Bin across all drives."""
    info = _SHQUERYRBINFO()
    info.cbSize = ctypes.sizeof(info)
    hr = ctypes.windll.shell32.SHQueryRecycleBinW(None, ctypes.byref(info))
    if hr != 0:
        raise OSError(f"SHQueryRecycleBin failed (0x{hr & 0xFFFFFFFF:08X})")
    return int(info.i64Size), int(info.i64NumItems)


def recycle_empty():
    # SHERB_NOCONFIRMATION | SHERB_NOPROGRESSUI | SHERB_NOSOUND
    hr = ctypes.windll.shell32.SHEmptyRecycleBinW(None, None, 0x1 | 0x2 | 0x4)
    if hr not in (0, -2147418113):                  # S_OK, or "already empty"
        raise OSError(f"SHEmptyRecycleBin failed (0x{hr & 0xFFFFFFFF:08X})")


def analyze_target(tid):
    """How much a target could free. Deletes nothing."""
    if tid == "recycle":
        size, items = recycle_info()
        return {"bytes": size, "files": items, "skipped": 0, "recent": 0, "errors": []}
    stats = {"bytes": 0, "files": 0, "skipped": 0, "recent": 0, "errors": []}
    for path in target_paths(tid):
        walk_clean(path, False, TEMP_MIN_AGE if tid == "temp" else None, stats)
    return stats


def clean_target(tid):
    """Delete a target's files, skipping anything locked. Never raises for a locked file."""
    if tid == "recycle":
        size, items = recycle_info()
        if items:
            recycle_empty()
        return {"bytes": size, "files": items, "skipped": 0, "recent": 0, "errors": []}
    stats = {"bytes": 0, "files": 0, "skipped": 0, "recent": 0, "errors": []}
    for path in target_paths(tid):
        walk_clean(path, True, TEMP_MIN_AGE if tid == "temp" else None, stats)
    return stats


# ---- per-item breakdown (the Cleaner tab lists every folder / file it would clean) ----------
CLEAN_ABOUT = {
    "temp": "Windows and your apps create temporary files while they work and often leave them "
            "behind. Files changed in the last 24 hours are always kept, because a program may "
            "still be using them. Everything listed here can be deleted safely.",
    "chrome_cache": "Chrome keeps copies of pages, scripts and images so websites open faster. "
                    "Deleting the cache frees space and you stay signed in; sites may load a little "
                    "slower the first time you visit them again.",
    "edge_cache": "Edge keeps copies of pages, scripts and images so websites open faster. "
                  "Deleting the cache frees space and you stay signed in; sites may load a little "
                  "slower the first time you visit them again.",
    "dumps": "When a program or Windows crashes, a memory dump can be saved to help find the cause. "
             "Unless you are troubleshooting a crash right now, they are safe to delete.",
    "dev_caches": "Programming tools (npm, pip, NuGet, Gradle, Go, Cargo...) keep copies of every package they "
                  "download. Clearing them frees space; a tool downloads a package again the next time a "
                  "project needs it. Your projects and installed packages are not touched.",
    "wer": "Windows Error Reporting keeps copies of problem reports about apps and Windows that "
           "were already sent or are waiting to be sent. They are safe to delete.",
    "recycle": "Files you delete stay in the Recycle Bin until it is emptied. Emptying it is "
               "permanent - these files cannot be restored afterwards.",
    "chrome_cookies": "Cookies keep you signed in to websites and remember your site settings. "
                      "Deleting them signs you out of every website in Chrome.",
    "edge_cookies": "Cookies keep you signed in to websites and remember your site settings. "
                    "Deleting them signs you out of every website in Edge.",
}


def _dump_roots():
    out = []
    for base, *rest in ((os.environ.get("LOCALAPPDATA", ""), "CrashDumps"),
                        (os.environ.get("SystemRoot", ""), "Minidump")):
        p = os.path.join(base, *rest) if base else ""
        if p and _safe_dir(p):
            out.append(p)
    return out


def _wer_roots():
    out = []
    for base in (os.environ.get("ProgramData", ""), os.environ.get("LOCALAPPDATA", "")):
        for leaf in ("ReportArchive", "ReportQueue"):
            p = os.path.join(base, "Microsoft", "Windows", "WER", leaf) if base else ""
            if p and _safe_dir(p):
                out.append(p)
    return out


def _empty_stats():
    return {"bytes": 0, "files": 0, "skipped": 0, "recent": 0, "errors": []}


def _scan_children(root, min_age, rmdir, cancel=None):
    """One item per sub-folder of root (measured), plus one item for the loose files in root."""
    items, loose = [], []
    try:
        entries = list(os.scandir(root))
    except OSError:
        return items
    for e in entries:
        if cancel is not None and cancel.is_set():
            break
        try:
            st = e.stat(follow_symlinks=False)
            if e.is_symlink() or getattr(st, "st_file_attributes", 0) & REPARSE_POINT:
                continue                                   # never follow or remove links
            if e.is_dir(follow_symlinks=False):
                s = walk_clean(e.path, False, min_age)
                if s["files"] or s["bytes"]:
                    items.append({"label": e.name, "paths": [e.path], "bytes": s["bytes"],
                                  "files": s["files"], "kind": "folder", "rmdir": rmdir, "root": root})
            else:
                loose.append(e.path)
        except OSError:
            continue
    if loose:
        s = _empty_stats()
        for p in loose:
            walk_clean(p, False, min_age, s)
        if s["files"]:
            where = os.path.join(os.path.basename(os.path.dirname(root)), os.path.basename(root))
            items.append({"label": f"Loose files in {where}", "paths": loose, "bytes": s["bytes"],
                          "files": s["files"], "kind": "files", "rmdir": False, "root": root})
    return items


def recycle_info_drive(root):
    """(bytes, items) in one drive's Recycle Bin, e.g. root='C:\\'."""
    info = _SHQUERYRBINFO()
    info.cbSize = ctypes.sizeof(info)
    hr = ctypes.windll.shell32.SHQueryRecycleBinW(ctypes.c_wchar_p(root), ctypes.byref(info))
    if hr != 0:
        raise OSError(f"SHQueryRecycleBin({root}) failed (0x{hr & 0xFFFFFFFF:08X})")
    return int(info.i64Size), int(info.i64NumItems)


def recycle_empty_drive(root):
    hr = ctypes.windll.shell32.SHEmptyRecycleBinW(None, ctypes.c_wchar_p(root), 0x1 | 0x2 | 0x4)
    if hr not in (0, -2147418113):
        raise OSError(f"SHEmptyRecycleBin({root}) failed (0x{hr & 0xFFFFFFFF:08X})")


def clean_items(tid, cancel=None):
    """Everything a category would clean, as a list of items (biggest first). Deletes nothing."""
    items = []
    if tid == "recycle":
        for d in list_drives():
            root = d["letter"] + "\\"
            try:
                size, n = recycle_info_drive(root)
            except OSError:
                continue
            if n:
                items.append({"label": f"Recycle Bin on {d['letter']}", "paths": [], "drive": root,
                              "bytes": size, "files": n, "kind": "bin", "rmdir": False, "root": root})
    elif tid == "temp":
        for r in temp_roots():
            items += _scan_children(r, TEMP_MIN_AGE, True, cancel)
    elif tid in ("chrome_cache", "edge_cache"):
        for prof in chromium_profiles(browser_user_data(tid.split("_")[0])):
            for leaf in ("Cache", "Code Cache", "GPUCache"):
                full = os.path.join(prof, leaf)
                if os.path.isdir(full) and not os.path.islink(full):
                    s = walk_clean(full, False)
                    if s["files"]:
                        items.append({"label": f"{os.path.basename(prof)} \u00b7 {leaf}", "paths": [full],
                                      "bytes": s["bytes"], "files": s["files"], "kind": "folder",
                                      "rmdir": False, "root": full})
    elif tid in ("chrome_cookies", "edge_cookies"):
        for prof in chromium_profiles(browser_user_data(tid.split("_")[0])):
            paths = [os.path.join(prof, *n) for n in (("Network", "Cookies"), ("Network", "Cookies-journal"),
                                                     ("Cookies",), ("Cookies-journal",))]
            paths = [p for p in paths if os.path.isfile(p)]
            if paths:
                s = _empty_stats()
                for p in paths:
                    walk_clean(p, False, None, s)
                items.append({"label": f"{os.path.basename(prof)} cookies", "paths": paths, "bytes": s["bytes"],
                              "files": s["files"], "kind": "cookie", "rmdir": False, "root": prof})
    elif tid == "dumps":
        for r in _dump_roots():
            items += _scan_children(r, None, True, cancel)
        full = os.path.join(os.environ.get("SystemRoot", ""), "MEMORY.DMP")
        if os.environ.get("SystemRoot") and os.path.isfile(full):
            s = walk_clean(full, False)
            items.append({"label": "MEMORY.DMP (full crash dump)", "paths": [full], "bytes": s["bytes"],
                          "files": s["files"], "kind": "file", "rmdir": False, "root": full})
    elif tid == "wer":
        for r in _wer_roots():
            items += _scan_children(r, None, True, cancel)
    elif tid == "dev_caches":
        for label, path in dev_cache_dirs():
            s = walk_clean(path, False)
            if s["files"]:
                items.append({"label": label, "paths": [path], "bytes": s["bytes"], "files": s["files"],
                              "kind": "folder", "rmdir": False, "root": path})
    items.sort(key=lambda i: -i["bytes"])
    return items


def clean_item(tid, item):
    """Delete one listed item. Only paths inside the item's own root are touched, links are
    never followed, recent temp files are kept and locked files are skipped (never raises
    for a locked file)."""
    stats = _empty_stats()
    if item["kind"] == "bin":
        recycle_empty_drive(item["drive"])
        stats["bytes"], stats["files"] = item["bytes"], item["files"]
        return stats
    min_age = TEMP_MIN_AGE if tid == "temp" else None
    root_real = os.path.normcase(os.path.realpath(item["root"]))
    for p in item["paths"]:
        real = os.path.normcase(os.path.realpath(p))
        if not (real == root_real or real.startswith(root_real.rstrip("\\/") + os.sep)):
            stats["skipped"] += 1
            stats["errors"].append(f"{p}: outside {item['root']} - left alone")
            continue
        walk_clean(p, True, min_age, stats)
        if item.get("rmdir") and real != root_real and os.path.isdir(p) and not os.path.islink(p):
            try:
                os.rmdir(p)                                # only succeeds when it is now empty
            except OSError:
                pass
    return stats


def running_processes():
    """Lower-case names of running processes (empty set if the check fails)."""
    try:
        out = subprocess.run(["tasklist", "/FO", "CSV", "/NH"], capture_output=True, text=True,
                             creationflags=CREATE_NO_WINDOW, timeout=20).stdout
    except Exception:
        return set()
    return {line.split('","')[0].strip('"').lower() for line in out.splitlines() if line.strip()}


# --------------------------------------------------------------------------
# Uninstaller (backend): installed programs from the Windows registry
# --------------------------------------------------------------------------
try:
    import winreg
except ImportError:                     # not Windows (only happens in tests)
    winreg = None

UNINSTALL_KEY = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
GUID_RE = re.compile(r"\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}")
RISKY_RE = re.compile(r"visual c\+\+|\.net|redistributable|runtime|webview2|windows|driver|nvidia|"
                      r"intel\(r\)|amd |realtek|chipset|framework", re.I)
UPDATE_RE = re.compile(r"^(KB\d{6,}|(Security|Hotfix|Update) (Update )?for )", re.I)
MSI_REBOOT_OK = (0, 3010, 1641)         # success / success, restart needed


def _reg_views():
    return [(winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_64KEY, "HKLM"),
            (winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_32KEY, "HKLM"),
            (winreg.HKEY_CURRENT_USER, winreg.KEY_WOW64_64KEY, "HKCU"),
            (winreg.HKEY_CURRENT_USER, winreg.KEY_WOW64_32KEY, "HKCU")]


def _qv(key, name):
    try:
        return winreg.QueryValueEx(key, name)[0]
    except OSError:
        return None


def _fmt_date(raw):
    raw = str(raw or "").strip()
    return f"{raw[0:4]}-{raw[4:6]}-{raw[6:8]}" if re.fullmatch(r"\d{8}", raw) else ""


def read_installed_programs():
    """Every uninstallable program listed in the registry (no Windows updates / hidden components)."""
    if winreg is None:
        raise RuntimeError("The program list needs Windows.")
    out, seen = [], set()
    for hive, view, hive_name in _reg_views():
        try:
            root = winreg.OpenKey(hive, UNINSTALL_KEY, 0, winreg.KEY_READ | view)
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(root, i)
                except OSError:
                    break
                i += 1
                try:
                    k = winreg.OpenKey(root, sub, 0, winreg.KEY_READ | view)
                except OSError:
                    continue
                try:
                    name = str(_qv(k, "DisplayName") or "").strip()
                    if not name or _qv(k, "SystemComponent") == 1 or _qv(k, "ParentKeyName"):
                        continue
                    if str(_qv(k, "ReleaseType") or "").lower() in ("update", "hotfix", "security update", "service pack"):
                        continue
                    if UPDATE_RE.match(name):
                        continue
                    uninstall = str(_qv(k, "UninstallString") or "").strip()
                    quiet = str(_qv(k, "QuietUninstallString") or "").strip()
                    guid = None
                    if GUID_RE.fullmatch(sub) and (_qv(k, "WindowsInstaller") == 1 or "msiexec" in uninstall.lower()):
                        guid = sub
                    else:
                        m = re.search(r"(?i)msiexec(?:\.exe)?\"?\s+/[ix]\s*(" + GUID_RE.pattern + ")", uninstall)
                        guid = m.group(1) if m else None
                    if not (uninstall or quiet or guid):
                        continue
                    ver = str(_qv(k, "DisplayVersion") or "").strip()
                    pub = str(_qv(k, "Publisher") or "").strip()
                    ident = (name.lower(), ver, pub.lower())
                    if ident in seen:
                        continue
                    seen.add(ident)
                    size = _qv(k, "EstimatedSize")
                    no_remove = _qv(k, "NoRemove") == 1
                    out.append({
                        "id": f"{hive_name}|{view}|{sub}", "name": name, "version": ver, "publisher": pub,
                        "date": _fmt_date(_qv(k, "InstallDate")),
                        "size_kb": int(size) if isinstance(size, int) else 0,
                        "uninstall": uninstall, "quiet": quiet, "guid": guid, "no_remove": no_remove,
                        "risky": bool(RISKY_RE.search(name + " " + pub)),
                        "hive": hive, "view": view, "subkey": sub,
                        "location": str(_qv(k, "InstallLocation") or "").strip(),
                        "site": next((str(u).strip() for u in (_qv(k, "URLUpdateInfo"), _qv(k, "URLInfoAbout"),
                                                                 _qv(k, "HelpLink"))
                                      if u and str(u).strip().lower().startswith(("http://", "https://"))), ""),
                        "icon": str(_qv(k, "DisplayIcon") or "").strip(),
                    })
                finally:
                    winreg.CloseKey(k)
        finally:
            winreg.CloseKey(root)
    out.sort(key=lambda e: e["name"].lower())
    return out


def fmt_size(kb):
    if not kb:
        return ""
    mb = kb / 1024
    return f"{mb / 1024:.1f} GB" if mb >= 1024 else f"{mb:.0f} MB" if mb >= 1 else f"{kb} KB"


# ---- leftovers after uninstalling -------------------------------------------------------------
# Folder names never offered (shared by many programs, part of Windows, or one of your own
# folders), at any level.
LEFTOVER_NEVER = {"windows", "microsoft", "common files", "windowsapps", "packages", "temp", "programs",
                  "microsoft shared", "windows defender", "windows nt", "system32", "installer",
                  "package cache", "nvidia", "nvidia corporation", "intel", "amd", "realtek", "google",
                  "mozilla", "apple", "adobe", "oracle", "java", "python", "steam", "dotnet", ".net",
                  "reference assemblies", "msbuild", "internet explorer", "windows kits", "users",
                  # shared plug-in folders (one program's entry can point at the whole folder)
                  "vstplugins", "vst plugins", "vst", "vst2", "vst3", "vst3 presets", "clap", "aax",
                  "plug-ins", "plugins", "steinberg", "presets", "audio", "fonts",
                  # your own folders and the profile's own parts
                  "documents", "desktop", "downloads", "music", "pictures", "videos", "saved games",
                  "onedrive", "appdata", "local", "locallow", "roaming", "contacts", "favorites", "links",
                  "searches", "3d objects", "source", "repos", "projects", "start menu", "startup",
                  "my games", "games", "bin", "lib", "data", "cache", "update", "updates", "x64", "x86"}
_LEFTOVER_NEVER_N = None

# Words dropped when matching names: company suffixes, and generic tails ("Foo Software" -> "foo").
_PUB_FILLER = {"inc", "ltd", "llc", "corp", "corporation", "co", "company", "gmbh", "ag", "sa", "srl",
               "software", "technology", "technologies", "team", "vr", "the", "limited", "studio", "studios"}
_NAME_TAILS = ("software", "application", "app", "desktop", "client", "service", "services", "launcher",
               "suite", "standalone", "x64", "x86")


def _norm_name(s):
    """'Foo Bar 2.3 (x64)' -> 'foobar': letters and digits only, version and bitness dropped."""
    s = re.sub(r"\(.*?\)|\bv?\d+(\.\d+)+\b|\b(x64|x86|64-bit|32-bit|version)\b", " ", s.lower())
    return re.sub(r"[^a-z0-9]+", "", s)


def _never(name):
    global _LEFTOVER_NEVER_N
    if _LEFTOVER_NEVER_N is None:
        _LEFTOVER_NEVER_N = {_norm_name(n) for n in LEFTOVER_NEVER} - {""}
    return name.lower() in LEFTOVER_NEVER or _norm_name(name.lstrip(".")) in _LEFTOVER_NEVER_N


def _pub_variants(pub):
    """'Avid Technology, Inc.' -> {'avidtechnologyinc', 'avid'}."""
    pub = (pub or "").strip()
    if not pub:
        return set()
    words = [w for w in (_norm_name(w) for w in re.split(r"[\s,&./-]+", pub)) if w]
    core = [w for w in words if w not in _PUB_FILLER]
    out = {_norm_name(pub), "".join(core)}
    if core:
        out.add(core[0])
    return {v for v in out if len(v) >= 4}


def _name_variants(e):
    """(full, short): names a removed program's folders may carry. full: its whole name (and
    without a generic tail like 'Software'); short: also without the publisher's words in front
    ('Avid Pro Tools' -> 'protools'), only trusted inside the publisher's own folder."""
    raw = re.sub(r"\(.*?\)|\bv?\d+(\.\d+)+\b|\bversion\b.*$", " ", e["name"], flags=re.I)
    full = {_norm_name(e["name"])}
    words = [w for w in re.split(r"[\s:_]+", raw) if _norm_name(w)]
    pubw = {_norm_name(w) for w in re.split(r"[\s,&./-]+", e.get("publisher", ""))} - {""} - _PUB_FILLER
    i = 0
    while i < len(words) - 1 and _norm_name(words[i]) in pubw:
        i += 1
    short = {_norm_name(" ".join(words[i:]))}
    for group in (full, short):
        for v in list(group):
            for tail in _NAME_TAILS:
                if v.endswith(tail) and len(v) - len(tail) >= 4:
                    group.add(v[:-len(tail)])
    full = {v for v in full if len(v) >= 4}
    return full, {v for v in short | full if len(v) >= 4}


def _folder_size(path, limit=20000):
    total = n = 0
    for root, _dirs, files in os.walk(path):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(root, f))
            except OSError:
                pass
            n += 1
            if n >= limit:
                return total
    return total


def _shortcut_points_into(lnk, folder):
    """Whether a .lnk file names a path inside folder (its target is stored as plain text)."""
    try:
        with open(lnk, "rb") as f:
            raw = f.read(64 * 1024)
    except OSError:
        return False
    want = os.path.normcase(folder.rstrip("\\/")) + "\\"
    for text in (raw.decode("latin-1"), raw.decode("utf-16-le", "ignore")):
        if want in text.lower():
            return True
    return False


def find_leftovers(removed, installed):
    """What the removed programs left behind: [dict(kind 'folder'|'file'|'registry', path, why,
    size, tick)]. Only clear matches, never a shared or system place, never anything a program that
    is still installed uses (its folder, or its publisher's folder/key). tick False: offered but
    not ticked, because it may hold your own work (saves, projects, documents)."""
    keep_locs = [os.path.normcase(os.path.abspath(e["location"])) for e in installed if e.get("location")]
    keep_pubs = set().union(*(_pub_variants(e.get("publisher", "")) for e in installed)) if installed else set()
    keep_names = {_norm_name(e["name"]) for e in installed}
    app_dir = os.path.normcase(os.path.dirname(os.path.abspath(sys.executable)))
    home = os.environ.get("USERPROFILE", "") or os.path.expanduser("~")
    docs = os.path.join(home, "Documents")
    personal = [d for d in (docs, os.path.join(home, "Saved Games"), os.path.join(docs, "My Games"))
                if os.path.isdir(d)]
    roots = [os.environ.get(v, "") for v in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432", "ProgramData",
                                             "LOCALAPPDATA", "APPDATA")]
    roots.append(os.path.join(home, "AppData", "LocalLow"))
    roots = [r for r in dict.fromkeys(roots) if r and os.path.isdir(r)]
    protected = {os.path.normcase(os.path.abspath(p)) for p in roots + personal + [
        os.environ.get("SystemRoot", r"C:\Windows"), home, os.path.expanduser("~"), os.path.join(home, "Desktop"),
        os.path.join(home, "AppData")] if p}
    menus = [os.path.join(os.environ.get(v, ""), "Microsoft", "Windows", "Start Menu", "Programs")
             for v in ("APPDATA", "ProgramData")]
    desktops = [os.path.join(home, "Desktop"), os.path.join(os.environ.get("PUBLIC", r"C:\Users\Public"), "Desktop"),
                os.path.join(os.environ.get("OneDrive", "") or os.path.join(home, "OneDrive"), "Desktop")]
    protected |= {os.path.normcase(os.path.abspath(p)) for p in menus + desktops if p}
    out, seen = [], set()
    listing = {}

    def kids(d):
        if d not in listing:
            try:
                listing[d] = os.listdir(d)
            except OSError:
                listing[d] = []
        return listing[d]

    def safe(path, folder=True):
        p = os.path.normcase(os.path.abspath(path))
        if p in seen or p in protected or len(p) <= 3:
            return False
        if not (os.path.isdir(path) if folder else os.path.isfile(path)):
            return False
        if folder and _never(os.path.basename(p)):
            return False
        if p == app_dir or app_dir.startswith(p + os.sep):          # this app itself
            return False
        for loc in keep_locs:                                        # used by a program still installed
            if loc == p or loc.startswith(p + os.sep) or p.startswith(loc + os.sep):
                return False
        return True

    def add(path, why, kind="folder", tick=True):
        if safe(path, kind == "folder"):
            seen.add(os.path.normcase(os.path.abspath(path)))
            try:
                size = _folder_size(path) if kind == "folder" else os.path.getsize(path)
            except OSError:
                size = 0
            out.append({"kind": kind, "path": path, "why": why, "size": size, "tick": tick})

    for e in removed:
        full, short = _name_variants(e)
        pubs = _pub_variants(e.get("publisher", ""))
        if not full or full & keep_names:                # too vague, or another version still installed
            continue
        loc = (e.get("location") or "").strip().strip('"').rstrip("\\/")
        # its install folder, only when the folder is named after it: some entries point at a
        # shared folder (all VST plug-ins, a whole publisher's folder)
        if loc and _norm_name(os.path.basename(loc)) in short:
            add(loc, f"{e['name']}'s install folder")
        else:
            loc = ""                                      # (and shortcuts into it prove nothing)
        for root in roots + personal:
            mine = root in personal                       # your own files: offered, not ticked
            why = (f"{e['name']}'s files in your {os.path.basename(root)} (may hold saves or projects)"
                   if mine else f"Named after {e['name']}")
            for d in kids(root):
                nd, full_path = _norm_name(d.lstrip(".")), os.path.join(root, d)
                if nd in full:
                    add(full_path, why, tick=not mine)
                elif nd in pubs and os.path.isdir(full_path):            # Publisher\Program
                    subs = kids(full_path)
                    for s in subs:
                        if _norm_name(s) in short:
                            add(os.path.join(full_path, s), why, tick=not mine)
                    if (not mine and not (pubs & keep_pubs) and subs
                            and all(_norm_name(s) in short for s in subs)):
                        add(full_path, f"{e.get('publisher')}'s folder (only held {e['name']})")
        # dot-folders in your user folder (.foo)
        for d in kids(home):
            if d.startswith(".") and _norm_name(d) in full:
                add(os.path.join(home, d), f"Named after {e['name']}")
        # Start menu entries and desktop shortcuts
        for menu in menus:
            for d in kids(menu):
                p = os.path.join(menu, d)
                stem = os.path.splitext(d)[0]
                if os.path.isdir(p):
                    if _norm_name(stem) in full or (_norm_name(stem) in pubs and not (pubs & keep_pubs)
                                                   and kids(p) and all(_norm_name(os.path.splitext(s)[0]) in short
                                                                       for s in kids(p))):
                        add(p, f"{e['name']}'s Start menu folder")
                elif d.lower().endswith(".lnk") and (_norm_name(stem) in full
                                                     or (loc and _shortcut_points_into(p, loc))):
                    add(p, f"{e['name']}'s Start menu shortcut", "file")
        for desk in desktops:
            for d in kids(desk):
                p = os.path.join(desk, d)
                if d.lower().endswith(".lnk") and (_norm_name(os.path.splitext(d)[0]) in full
                                                   or (loc and _shortcut_points_into(p, loc))):
                    add(p, f"{e['name']}'s desktop shortcut", "file")
        # registry: Software\Publisher\Program, and the uninstall entry if it was left behind
        if winreg is not None:
            for hive, hname in ((winreg.HKEY_CURRENT_USER, "HKCU"), (winreg.HKEY_LOCAL_MACHINE, "HKLM")):
                for base in ("Software", r"Software\WOW6432Node"):
                    for pkey in {e.get("publisher", "").strip(), e["name"].split(" ")[0]} - {""}:
                        if _never(pkey) or _norm_name(pkey) in keep_names:
                            continue
                        bare = re.sub(r"\s*\(.*?\)|\s+v?\d+(\.\d+)+.*$", "", e["name"]).strip()   # no version
                        for sub in dict.fromkeys((f"{base}\\{pkey}\\{e['name']}", f"{base}\\{pkey}\\{bare}")):
                            try:
                                winreg.OpenKey(hive, sub, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY).Close()
                            except OSError:
                                continue
                            path = f"{hname}\\{sub}"
                            if path.lower() not in seen:
                                seen.add(path.lower())
                                out.append({"kind": "registry", "path": path, "why": f"Settings of {e['name']}",
                                            "size": 0, "tick": True})
            try:
                winreg.OpenKey(e["hive"], UNINSTALL_KEY + "\\" + e["subkey"], 0,
                               winreg.KEY_READ | e["view"]).Close()
                key = UNINSTALL_KEY
                if e["view"] == winreg.KEY_WOW64_32KEY and e["hive"] == winreg.HKEY_LOCAL_MACHINE:
                    key = re.sub(r"(?i)^software\\", r"SOFTWARE\\WOW6432Node\\", key, count=1)   # as reg.exe sees it
                path = ("HKLM" if e["hive"] == winreg.HKEY_LOCAL_MACHINE else "HKCU") + "\\" + key + "\\" + e["subkey"]
                out.append({"kind": "registry", "path": path, "why": f"{e['name']} is still listed as installed",
                            "size": 0, "tick": True})
            except (OSError, KeyError):
                pass
    # a folder or file inside another offered folder goes with it: list only the outer one
    folders = [os.path.normcase(os.path.abspath(it["path"])) for it in out if it["kind"] == "folder"]
    return [it for it in out if it["kind"] == "registry" or not any(
        os.path.normcase(os.path.abspath(it["path"])).startswith(f + os.sep) for f in folders)]


def recycle(path):
    """Move a file or folder to the Recycle Bin (it can be restored from there). Raises OSError."""
    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", ctypes.c_void_p), ("wFunc", ctypes.c_uint), ("pFrom", ctypes.c_wchar_p),
                    ("pTo", ctypes.c_wchar_p), ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", ctypes.c_int),
                    ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", ctypes.c_wchar_p)]
    FO_DELETE, FOF_SILENT, FOF_NOCONFIRMATION, FOF_ALLOWUNDO, FOF_NOERRORUI = 3, 4, 0x10, 0x40, 0x400
    # Without this, FOF_NOCONFIRMATION makes Windows delete for good, without asking, anything too
    # big for the Recycle Bin (or on a drive whose bin is off). With it, Windows asks first; a "No"
    # comes back as an aborted operation, so the caller reports it as not moved.
    FOF_WANTNUKEWARNING = 0x4000
    op = SHFILEOPSTRUCTW(None, FO_DELETE, os.path.abspath(path) + "\0", None,
                         FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI | FOF_WANTNUKEWARNING,
                         0, None, None)
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc != 0 or op.fAnyOperationsAborted:
        raise OSError(f"Windows couldn't move it to the Recycle Bin (code {rc:#x})")


def backups_dir():
    base = os.path.dirname(settings_path() or os.path.join(tempfile.gettempdir(), "x"))
    path = os.path.join(base, "Backups")
    os.makedirs(path, exist_ok=True)
    return path


def driver_backups_dir():
    path = os.path.join(backups_dir(), "Drivers")
    os.makedirs(path, exist_ok=True)
    return path


def devices_for_updates(installed, updates):
    """The installed devices the chosen updates replace a driver of (matched by device name)."""
    by_name = {}
    for d in installed:
        by_name.setdefault((d.get("DeviceName") or "").strip().lower(), d)
    out = []
    for u in updates:
        d = by_name.get((u.get("model") or "").strip().lower())
        if d is not None and d not in out:
            out.append(d)
    return out


def backup_drivers(devices, log, keep_days=120):
    """Copy each device's current third-party driver package (pnputil /export-driver) before
    it is replaced, so it can be put back. Windows' own inbox drivers need no copy. Returns
    [{'device', 'hwid', 'version', 'folder'}] for the ones saved. Copies older than keep_days
    are removed."""
    root = driver_backups_dir()
    cutoff = time.time() - keep_days * 86400
    for name in os.listdir(root):
        p = os.path.join(root, name)
        try:
            if os.path.isdir(p) and os.path.getmtime(p) < cutoff:
                shutil.rmtree(p, ignore_errors=True)
        except OSError:
            pass
    saved = []
    for d in devices:
        inf = (d.get("InfName") or "").strip()
        hwid = (d.get("HardWareID") or "").strip()
        if not re.fullmatch(r"oem\d+\.inf", inf, re.I) or not hwid:
            continue
        safe = re.sub(r"[^A-Za-z0-9._-]+", "_", d.get("DeviceName") or "device")[:60]
        folder = os.path.join(root, f"{time.strftime('%Y%m%d-%H%M%S')}_{safe}")
        os.makedirs(folder, exist_ok=True)                      # pnputil needs the folder to exist
        rc, out, err = run_cmd(["pnputil", "/export-driver", inf, folder], timeout=600)
        if rc == 0 and glob.glob(os.path.join(folder, "*.inf")):
            saved.append({"device": d.get("DeviceName") or "", "hwid": hwid,
                          "version": d.get("DriverVersion") or "", "folder": folder})
            log(f"Backed up the current driver of {d.get('DeviceName')} ({d.get('DriverVersion')}).")
        else:
            _remove_quietly(folder)
            log(f"Couldn't back up the driver of {d.get('DeviceName')}: {(err or out).strip()[:200]}")
    return saved


def rollback_drivers(backups):
    """Put backed-up drivers back, forcing each onto its device even though it is older (what
    Device Manager's Roll Back does). Returns (ok, message)."""
    done, errors, reboot_any = [], [], False
    for b in backups:
        infs = sorted(glob.glob(os.path.join(b.get("folder") or "", "*.inf")))
        if not infs:
            errors.append(f"{b.get('device')}: the backup is gone")
            continue
        reboot = ctypes.c_int(0)
        f = ctypes.WinDLL("newdev", use_last_error=True).UpdateDriverForPlugAndPlayDevicesW
        f.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_uint32,
                      ctypes.POINTER(ctypes.c_int)]
        f.restype = ctypes.c_int
        if f(None, b["hwid"], infs[0], 1, ctypes.byref(reboot)):        # 1 = INSTALLFLAG_FORCE
            done.append(f"{b.get('device')} is back on {b.get('version')}")
            reboot_any = reboot_any or bool(reboot.value)
        else:
            errors.append(f"{b.get('device')}: Windows refused ({ctypes.FormatError(ctypes.get_last_error()).strip()})")
    msg = "; ".join(done + errors) + (". Restart the PC to finish." if reboot_any else "")
    return (not errors and bool(done)), msg or "Nothing to roll back."


def restore_from_recycle(path):
    """Put a file or folder this app sent to the Recycle Bin back where it was (the newest
    copy deleted from that place). Returns (ok, message)."""
    if os.path.exists(path):
        return False, "Something with that name is already back in its place."
    path = os.path.abspath(path)
    script = (
        "$ErrorActionPreference='Stop'; $want=" + _ps_quote(path) + ";"
        " $dir=[IO.Path]::GetDirectoryName($want); $n=[IO.Path]::GetFileName($want);"
        " $nb=[IO.Path]::GetFileNameWithoutExtension($want); $best=$null; $bestT=[datetime]::MinValue;"
        " $rb=(New-Object -ComObject Shell.Application).Namespace(10);"
        " foreach($i in @($rb.Items())){ $from=[string]$i.ExtendedProperty('System.Recycle.DeletedFrom');"
        "  if($from.TrimEnd('\\') -ne $dir.TrimEnd('\\')){continue};"
        "  $real=[IO.Path]::GetFileName([string]$i.Path); $ext=[IO.Path]::GetExtension($real);"
        "  if($i.Name -ne $n -and $i.Name -ne $nb -and ($i.Name + $ext) -ne $n){continue};"
        "  $t=$i.ExtendedProperty('System.Recycle.DateDeleted'); if(-not $t){$t=[datetime]::MinValue};"
        "  if($t -ge $bestT){$best=$i; $bestT=$t} };"
        " if(-not $best){'NOTFOUND'; exit};"
        " $src=[string]$best.Path; New-Item -ItemType Directory -Force -Path $dir | Out-Null;"
        " Move-Item -LiteralPath $src -Destination $want;"
        " $info=Join-Path ([IO.Path]::GetDirectoryName($src)) ('$I' + [IO.Path]::GetFileName($src).Substring(2));"
        " if(Test-Path -LiteralPath $info){Remove-Item -LiteralPath $info -Force}; 'OK'")
    try:
        rc, out, err = _powershell(script, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as e:
        return False, str(e)
    if "NOTFOUND" in out:
        return False, "It's no longer in the Recycle Bin (emptied, or restored already)."
    if rc != 0 or "OK" not in out:
        return False, (err or out or "Windows didn't move it back").strip()[:300]
    return True, f"Restored {path}"


# ---- activity history: what the app changed, and how to undo it where that is possible ---------
HISTORY_MAX = 300
_history_lock = threading.Lock()


def history_path():
    base = settings_path()
    return os.path.join(os.path.dirname(base), "history.json") if base else ""


def load_history():
    """Newest last. Each: {t, title, detail, kind, undo (dict or None), undone (bool)}."""
    try:
        with open(history_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        return []
    out = []
    for h in data if isinstance(data, list) else []:
        if isinstance(h, dict) and _finite(h.get("t")) and isinstance(h.get("title"), str):
            out.append({"t": float(h["t"]), "title": h["title"][:300], "detail": str(h.get("detail", ""))[:600],
                        "kind": str(h.get("kind", "other"))[:20],
                        "undo": h["undo"] if isinstance(h.get("undo"), dict) else None,
                        "undone": bool(h.get("undone"))})
    return out[-HISTORY_MAX:]


def _save_history(items):
    path = history_path()
    if not path:
        return
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path + ".tmp", "w", encoding="utf-8") as fh:
            json.dump(items[-HISTORY_MAX:], fh)
        os.replace(path + ".tmp", path)
    except OSError:
        pass


def add_history(title, detail="", kind="other", undo=None):
    """Record one change (safe from any thread). undo: how to reverse it (see undo_history)."""
    with _history_lock:
        items = load_history()
        items.append({"t": time.time(), "title": title, "detail": detail, "kind": kind, "undo": undo,
                      "undone": False})
        _save_history(items)


def mark_history_undone(t):
    with _history_lock:
        items = load_history()
        for h in items:
            if h["t"] == t:
                h["undone"] = True
        _save_history(items)


UNDO_LABELS = {"startup": "Switch it back", "delay": "Put the old start back", "recycle": "Restore from Recycle Bin",
               "reg": "Restore the registry key", "unskip": "Offer that version again",
               "plan": "Put the old schedule back", "power": "Cancel it", "restore": "Open System Restore",
               "driver": "Roll back the driver"}


def undo_history_worker(h):
    """Undo a history entry's change; for the kinds that need no app page. Runs off the UI
    thread. Returns (ok, message)."""
    u = h.get("undo") or {}
    kind = u.get("type")
    if kind in ("startup", "delay"):
        pythoncom.CoInitialize()
        try:
            e = next((x for x in read_startup_entries() if x["id"] == u.get("id")), None)
            if e is None:
                return False, "That startup entry no longer exists."
            if kind == "startup":
                set_startup_enabled(e, bool(u.get("enabled")))
            else:
                secs = int(u.get("prev", 0))
                set_startup_delay(e, secs)
                if not secs:
                    set_startup_enabled(e, True)
        finally:
            pythoncom.CoUninitialize()
        return True, "Done."
    if kind == "recycle":
        return restore_from_recycle(str(u.get("path", "")))
    if kind == "reg":
        f = str(u.get("file", ""))
        if not os.path.isfile(f):
            return False, "The backup file is gone."
        rc, out, err = run_cmd(["reg", "import", f], timeout=60)
        return (True, "Registry key restored.") if rc == 0 else (False, (err or out).strip()[:300])
    if kind == "plan":
        return set_check_schedule(u.get("prev") if u.get("prev") in CHECK_PLANS else None)
    if kind == "driver":
        return rollback_drivers(u.get("backups") or [])
    return False, "This change can't be undone from here."


def remove_registry_key(path):
    """Export the key to a .reg backup (double-click it to restore), then delete it.
    Returns the backup file. Raises RuntimeError."""
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", path)[-120:]
    backup = os.path.join(backups_dir(), f"{time.strftime('%Y%m%d-%H%M%S')}_{safe}.reg")
    rc, out, err = run_cmd(["reg", "export", path, backup, "/y"], timeout=60)
    if rc != 0 or not os.path.isfile(backup):
        raise RuntimeError("couldn't back the key up first, so it was left alone: " + (err or out).strip()[:200])
    rc, out, err = run_cmd(["reg", "delete", path, "/f"], timeout=60)
    if rc != 0:
        raise RuntimeError((err or out).strip()[:200] or "Windows refused")
    return backup


def uninstall_command(e):
    """Command line that removes the program. Windows Installer packages use msiexec with a basic
    progress window and no prompts; everything else runs the program's own (quiet if offered) uninstaller."""
    if e["guid"]:
        return ["msiexec.exe", "/x", e["guid"], "/qb", "/norestart"]
    return e["quiet"] or e["uninstall"]


def program_still_installed(e):
    try:
        k = winreg.OpenKey(e["hive"], UNINSTALL_KEY + "\\" + e["subkey"], 0, winreg.KEY_READ | e["view"])
    except OSError:
        return False
    winreg.CloseKey(k)
    return True


def run_uninstall(e, log, wait_gone=30):
    """Run one program's uninstaller. Returns ('removed'|'cancelled'|'failed', detail).
    Success is decided by the program's registry entry disappearing, because many uninstallers
    hand over to a second process and exit straight away."""
    cmd = uninstall_command(e)
    log("   " + (" ".join(cmd) if isinstance(cmd, list) else cmd))
    proc = subprocess.Popen(cmd)
    try:
        rc = proc.wait(timeout=1800)
    except subprocess.TimeoutExpired:
        return "failed", "timed out after 30 minutes (the uninstaller may still be open)"
    end = time.time() + wait_gone
    while program_still_installed(e) and time.time() < end:
        time.sleep(1)
    if not program_still_installed(e):
        return "removed", ("restart needed" if rc in (3010, 1641) else "")
    if rc in (1602, 1223):
        return "cancelled", "cancelled in the uninstaller"
    return "failed", f"still installed after the uninstaller finished (exit code {u32(rc):#x})"


# ---- program icons (for the Uninstaller list) ------------------------------------------
class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_int32), ("biHeight", ctypes.c_int32),
                ("biPlanes", ctypes.c_uint16), ("biBitCount", ctypes.c_uint16), ("biCompression", ctypes.c_uint32),
                ("biSizeImage", ctypes.c_uint32), ("biXPelsPerMeter", ctypes.c_int32),
                ("biYPelsPerMeter", ctypes.c_int32), ("biClrUsed", ctypes.c_uint32), ("biClrImportant", ctypes.c_uint32)]


class _BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", _BITMAPINFOHEADER), ("bmiColors", ctypes.c_uint32 * 3)]


_ICON_API = None


def _icon_api():
    """user32/gdi32 functions with explicit 64-bit-safe signatures (handles are pointers)."""
    global _ICON_API
    if _ICON_API is None:
        u, g = ctypes.WinDLL("user32"), ctypes.WinDLL("gdi32")
        H, P = ctypes.c_void_p, ctypes.POINTER
        u.PrivateExtractIconsW.argtypes = [ctypes.c_wchar_p, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                           P(H), P(ctypes.c_uint), ctypes.c_uint, ctypes.c_uint]
        u.PrivateExtractIconsW.restype = ctypes.c_uint
        u.DrawIconEx.argtypes = [H, ctypes.c_int, ctypes.c_int, H, ctypes.c_int, ctypes.c_int,
                                 ctypes.c_uint, H, ctypes.c_uint]
        u.DrawIconEx.restype = ctypes.c_int
        u.DestroyIcon.argtypes = [H]
        u.DestroyIcon.restype = ctypes.c_int
        g.CreateCompatibleDC.argtypes = [H]
        g.CreateCompatibleDC.restype = H
        g.DeleteDC.argtypes = [H]
        g.DeleteDC.restype = ctypes.c_int
        g.CreateDIBSection.argtypes = [H, P(_BITMAPINFO), ctypes.c_uint, P(H), H, ctypes.c_uint32]
        g.CreateDIBSection.restype = H
        g.SelectObject.argtypes = [H, H]
        g.SelectObject.restype = H
        g.DeleteObject.argtypes = [H]
        g.DeleteObject.restype = ctypes.c_int
        _ICON_API = (u, g)
    return _ICON_API


def parse_icon_ref(ref):
    """'"C:\\App\\app.exe",0' -> ('C:\\App\\app.exe', 0); None when unusable."""
    s = os.path.expandvars(str(ref or "").strip())
    if not s:
        return None
    idx = 0
    m = re.match(r'^(.*?),\s*(-?\d+)\s*$', s)
    if m and not m.group(1).strip().endswith(":"):
        s, idx = m.group(1), int(m.group(2))
    s = s.strip().strip('"').strip()
    if not s or not os.path.isfile(s) or os.path.splitext(s)[1].lower() not in (".exe", ".ico", ".dll"):
        return None
    return s, idx


def extract_icon_rgba(path, index, size):
    """The icon at the requested size as RGBA bytes (size*size*4), or None.
    Drawn once on black and once on white: the difference gives true transparency,
    even for old icons that have no alpha channel."""
    u, g = _icon_api()
    hicon = ctypes.c_void_p()
    got = u.PrivateExtractIconsW(path, index, size, size, ctypes.byref(hicon), None, 1, 0)
    if not got or got == 0xFFFFFFFF or not hicon.value:
        return None
    dc = g.CreateCompatibleDC(None)
    if not dc:
        u.DestroyIcon(hicon)
        return None
    bmi = _BITMAPINFO()
    bmi.bmiHeader.biSize = ctypes.sizeof(_BITMAPINFOHEADER)
    bmi.bmiHeader.biWidth, bmi.bmiHeader.biHeight = size, -size      # top-down rows
    bmi.bmiHeader.biPlanes, bmi.bmiHeader.biBitCount = 1, 32
    bits = ctypes.c_void_p()
    bmp = g.CreateDIBSection(dc, ctypes.byref(bmi), 0, ctypes.byref(bits), None, 0)
    if not bmp or not bits.value:
        g.DeleteDC(dc)
        u.DestroyIcon(hicon)
        return None
    old = g.SelectObject(dc, bmp)
    n = size * size * 4
    shots = []
    try:
        for fill in (0x00, 0xFF):
            ctypes.memset(bits, fill, n)
            u.DrawIconEx(dc, 0, 0, hicon, size, size, 0, None, 3)    # DI_NORMAL
            shots.append(ctypes.string_at(bits, n))
    finally:
        g.SelectObject(dc, old)
        g.DeleteObject(bmp)
        g.DeleteDC(dc)
        u.DestroyIcon(hicon)
    black, white = shots
    out = bytearray(n)
    for i in range(0, n, 4):
        a = 255 - (white[i + 1] - black[i + 1])                        # green channel
        a = 0 if a < 0 else 255 if a > 255 else a
        if a:
            k = 255.0 / a
            out[i] = min(255, int(black[i + 2] * k))                   # BGRA -> RGBA
            out[i + 1] = min(255, int(black[i + 1] * k))
            out[i + 2] = min(255, int(black[i] * k))
        out[i + 3] = a
    return bytes(out) if any(out[3::4]) else None


# Program icons when DisplayIcon is missing or points at a file that's gone: the MSI's own
# product icon, then the program's main .exe in its install folder, then (marked "uninst",
# since many share a stock icon) its uninstaller.
_EXE_SKIP_RE = re.compile(r"(?i)(unins|uninst|setup|install|update|updater|crash|report|helper|"
                          r"redist|vc_?redist|dxsetup|elevat|service|svc|agent|cleanup|repair|"
                          r"register|activat|regsvr|notif|squirrel|7z|unzip)")
_NAME_TOKEN_RE = re.compile(r"[a-z0-9]+")
_NAME_NOISE = {"the", "x64", "x86", "64", "32", "bit", "version", "edition", "for", "and", "inc",
               "ltd", "llc", "corporation", "corp", "software", "audio", "app", "windows", "win",
               "pc", "pro", "v", "de", "by"}


def _name_tokens(s):
    return {t for t in _NAME_TOKEN_RE.findall(s.lower()) if t not in _NAME_NOISE and not t.isdigit()}


def _msi_product_icon(guid):
    """ProductIcon of an MSI product ({GUID}), via its packed key under Installer\\Products."""
    import winreg
    g = guid.strip("{}").replace("-", "")
    if len(g) != 32:
        return ""
    sw = lambda s: "".join(s[i + 1] + s[i] for i in range(0, len(s), 2))  # noqa: E731
    packed = (g[7::-1] + g[11:7:-1] + g[15:11:-1] + sw(g[16:])).upper()
    for root, path in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Classes\Installer\Products" + "\\" + packed),
                       (winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Installer\Products" + "\\" + packed)):
        try:
            with winreg.OpenKey(root, path) as k:
                v = winreg.QueryValueEx(k, "ProductIcon")[0]
                if v:
                    return str(v)
        except OSError:
            continue
    return ""


def _main_exe(folder, name, publisher):
    """The .exe in an install folder (or one level down) that best matches the program's name."""
    if not folder or not os.path.isdir(folder):
        return ""
    want = _name_tokens(name) - _name_tokens(publisher) or _name_tokens(name)
    found = []
    try:
        dirs = [folder]
        with os.scandir(folder) as it:
            for d in it:
                if d.is_file() and d.name.lower().endswith(".exe"):
                    found.append(d.path)
                elif d.is_dir() and len(dirs) < 12:
                    dirs.append(d.path)
        for sub in dirs[1:]:
            with os.scandir(sub) as it:
                found += [d.path for d in it if d.is_file() and d.name.lower().endswith(".exe")]
            if len(found) > 200:
                break
    except OSError:
        pass
    best, best_score = "", 0.0
    for p in found:
        stem = os.path.splitext(os.path.basename(p))[0]
        if _EXE_SKIP_RE.search(stem):
            continue
        toks = _name_tokens(stem) or {stem.lower()}
        score = len(toks & want) + (0.5 if any(t in stem.lower() for t in want) else 0.0)
        if os.path.dirname(p) == folder.rstrip("\\/"):
            score += 0.1                                          # (top-level beats a subfolder)
        if score > best_score:
            best, best_score = p, score
    return best if best_score >= 1.0 else ""


def _uninstaller_exe(cmd):
    s = os.path.expandvars(str(cmd or "").strip())
    m = re.match(r'^"([^"]+)"', s) or re.match(r"^(.+?\.exe)\b", s, re.I)
    p = m.group(1) if m else ""
    if not p or "msiexec" in p.lower() or "rundll32" in p.lower() or not os.path.isfile(p):
        return ""
    return p


def find_program_icon(e, size):
    """(rgba, source) for an installed program (an entry of read_installed_programs), or
    (None, ""). source is "own" for its real icon and "uninst" when it came from its
    uninstaller, which callers may drop when many unrelated programs share it."""
    tried = set()

    def grab(ref, kind):
        p = parse_icon_ref(ref)
        if not p or p in tried:
            return None
        tried.add(p)
        try:
            rgba = extract_icon_rgba(p[0], p[1], size)
        except Exception:
            rgba = None
        return (rgba, kind) if rgba else None

    got = grab(e.get("icon"), "own")
    if not got and e.get("guid"):
        got = grab(_msi_product_icon(e["guid"]), "own")
    if not got:
        loc = e.get("location") or ""
        if not loc:                                               # (no folder: the uninstaller's)
            u = _uninstaller_exe(e.get("uninstall"))
            loc = os.path.dirname(u) if u and not os.path.dirname(u).lower().endswith(("\\windows", "programdata")) else ""
        got = grab(_main_exe(loc, e.get("name", ""), e.get("publisher", "")), "own")
    if not got:
        got = grab(_uninstaller_exe(e.get("uninstall")), "uninst")
    return got or (None, "")


def rgba_to_photo(master, rgba, size, bg):
    """PhotoImage of the icon blended onto a solid background colour."""
    br, bgc, bb = (int(bg[i:i + 2], 16) for i in (1, 3, 5))
    rows = []
    for y in range(size):
        row = []
        for x in range(size):
            i = (y * size + x) * 4
            a = rgba[i + 3] / 255.0
            row.append("#%02x%02x%02x" % (int(rgba[i] * a + br * (1 - a)), int(rgba[i + 1] * a + bgc * (1 - a)),
                                          int(rgba[i + 2] * a + bb * (1 - a))))
        rows.append("{" + " ".join(row) + "}")
    img = tk.PhotoImage(master=master, width=size, height=size)
    img.put(" ".join(rows), to=(0, 0))
    return img


# --------------------------------------------------------------------------
# Startup apps (backend): the same entries and on/off switches Task Manager's
# Startup page uses. Nothing is deleted: disabling only flips the
# StartupApproved flag, so every change can be undone here or in Task Manager.
# --------------------------------------------------------------------------
_RUN = r"Software\Microsoft\Windows\CurrentVersion\Run"
_APPROVED = r"Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved"


def _startup_sources():
    """(hive, Run key or None, startup folder or None, StartupApproved subkey, label)."""
    hkcu, hklm = winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE
    appdata = os.environ.get("APPDATA", "")
    progdata = os.environ.get("ProgramData", r"C:\ProgramData")
    return [
        (hkcu, _RUN, None, "Run", "Registry (you)"),
        (hklm, _RUN, None, "Run", "Registry (all users)"),
        (hklm, r"Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run", None, "Run32",
         "Registry (32-bit)"),
        (hkcu, None, os.path.join(appdata, r"Microsoft\Windows\Start Menu\Programs\Startup"),
         "StartupFolder", "Folder (you)"),
        (hklm, None, os.path.join(progdata, r"Microsoft\Windows\Start Menu\Programs\StartUp"),
         "StartupFolder", "Folder (all users)"),
    ]


def _approved_enabled(hive, sub, name):
    """Task Manager's flag: no value or an even first byte = enabled; odd = disabled."""
    try:
        with winreg.OpenKey(hive, _APPROVED + "\\" + sub, 0,
                            winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
            data = winreg.QueryValueEx(k, name)[0]
    except OSError:
        return True
    return not (isinstance(data, (bytes, bytearray)) and data and data[0] & 1)


def startup_target(command):
    """Best guess at the program file a startup command runs."""
    cmd = os.path.expandvars((command or "").strip())
    if cmd.startswith('"'):
        path = cmd[1:].split('"', 1)[0]
    else:
        m = re.match(r"(.+?\.(?:exe|com|bat|cmd|vbs|js|ps1|lnk))(?=\s|$)", cmd, re.I)
        path = m.group(1) if m else cmd.split(" ", 1)[0]
    if path and not os.path.dirname(path):                 # e.g. "rundll32.exe ..."
        path = shutil.which(path) or path
    return path


def _shortcut_target(lnk):
    try:
        sc = win32com.client.Dispatch("WScript.Shell").CreateShortcut(lnk)
        return (sc.TargetPath or "").strip(), (sc.Arguments or "").strip()
    except Exception:
        return "", ""


def read_startup_entries():
    """Every startup app from the Run keys and Startup folders, with its on/off state."""
    entries = []
    for hive, run_key, folder, sub, label in _startup_sources():
        if run_key:
            try:
                with winreg.OpenKey(hive, run_key, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
                    i = 0
                    while True:
                        try:
                            name, val, _t = winreg.EnumValue(k, i)
                        except OSError:
                            break
                        i += 1
                        if not name or not isinstance(val, str):
                            continue
                        entries.append(dict(name=name, command=val, target=startup_target(val),
                                            source=label, hive=hive, sub=sub, key=name))
            except OSError:
                continue
        elif folder and os.path.isdir(folder):
            for fn in sorted(os.listdir(folder)):
                full = os.path.join(folder, fn)
                if fn.lower() == "desktop.ini" or not os.path.isfile(full):
                    continue
                target, args = (_shortcut_target(full) if fn.lower().endswith(".lnk")
                                else (full, ""))
                entries.append(dict(name=os.path.splitext(fn)[0],
                                    command=(f'"{target}" {args}'.strip() if target else full),
                                    target=target or full, source=label, hive=hive,
                                    sub=sub, key=fn, file=full))
    for e in entries:
        e["enabled"] = _approved_enabled(e["hive"], e["sub"], e["key"])
        e["id"] = hashlib.sha1(f"{e['source']}|{e['key']}".encode("utf-8")).hexdigest()[:16]
        e.update(publisher="", verified="Not checked", verify_kind="muted")
    return entries


def _ps_quote(s):
    return "'" + str(s).replace("'", "''") + "'"


def verify_startup_entries(entries, timeout=180):
    """Check that each entry's program exists, read its publisher and digital
    signature (one PowerShell call for all of them). Fills publisher/verified."""
    paths = sorted({e["target"] for e in entries if e["target"]})
    if not paths:
        return
    script = (
        "$ErrorActionPreference='SilentlyContinue'; $out=@(); foreach($p in @("
        + ",".join(_ps_quote(p) for p in paths) + ")){"
        " $r=[ordered]@{path=$p;exists=$false;status='';signer='';company=''};"
        " if(Test-Path -LiteralPath $p -PathType Leaf){ $r.exists=$true;"
        "  $s=Get-AuthenticodeSignature -LiteralPath $p; $r.status=[string]$s.Status;"
        "  if($s.SignerCertificate){$r.signer=$s.SignerCertificate.GetNameInfo('SimpleName',$false)};"
        "  $r.company=[string](Get-Item -LiteralPath $p).VersionInfo.CompanyName };"
        " $out+=[pscustomobject]$r }; ConvertTo-Json -InputObject $out -Compress")
    enc = __import__("base64").b64encode(script.encode("utf-16-le")).decode("ascii")
    rc, out, err = run_cmd(["powershell", "-NoProfile", "-NonInteractive",
                            "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc], timeout=timeout)
    try:
        info = {r["path"]: r for r in json.loads(out.strip() or "[]")}
    except ValueError:
        raise RuntimeError("could not check signatures: " + (err.strip() or out.strip())[:200])
    for e in entries:
        r = info.get(e["target"])
        if not r:
            continue
        e["publisher"] = (r.get("signer") or r.get("company") or "").strip()
        if not r.get("exists"):
            e["verified"], e["verify_kind"] = "File missing", "bad"
        elif r.get("status") == "Valid":
            e["verified"], e["verify_kind"] = "Signed", "good"
        elif r.get("status") == "NotSigned":
            e["verified"], e["verify_kind"] = "Not signed", "warn"
        else:                                     # HashMismatch, NotTrusted, UnknownError...
            e["verified"] = {"HashMismatch": "Bad signature", "NotTrusted": "Untrusted signer"}.get(
                r.get("status"), "Can't verify")
            e["verify_kind"] = "bad"


STARTUP_TASK_PATH = "\\PRO Driver Updater\\"         # Task Scheduler folder for delayed starts. Kept from the
#   old name on purpose: delays and schedules made by earlier versions live there.


def _startup_task_name(e):
    return "Delayed start - " + re.sub(r'[\\/:*?"<>|]+', " ", e["name"]).strip()[:120]


def _startup_command_parts(e):
    """(program, arguments) the entry runs."""
    cmd, target = (e.get("command") or "").strip(), e.get("target") or ""
    if cmd.startswith('"'):
        rest = cmd[1:].split('"', 1)[1] if '"' in cmd[1:] else ""
    elif target and cmd.lower().startswith(target.lower()):
        rest = cmd[len(target):]
    else:
        rest = cmd.split(" ", 1)[1] if " " in cmd else ""
    return os.path.expandvars(target), rest.strip()


STARTUP_INFO_DIR = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "wdi", "LogFiles",
                                "StartupInfo")


def _user_sid():
    try:
        import win32api
        import win32con
        import win32security
        tok = win32security.OpenProcessToken(win32api.GetCurrentProcess(), win32con.TOKEN_QUERY)
        return win32security.ConvertSidToStringSid(win32security.GetTokenInformation(tok, win32security.TokenUser)[0])
    except Exception:
        return ""


def parse_startup_info(text):
    """One StartupInfo XML (what Task Manager's 'Startup impact' is worked out from) ->
    {program path, lower case: {"cpu": seconds, "disk": bytes}}, summed over its processes."""
    import xml.etree.ElementTree as ET
    root = ET.fromstring(text)
    out = {}
    for el in root.iter():
        name = el.attrib.get("Name", "")
        if not name.lower().endswith(".exe"):
            continue
        cpu = disk = 0.0
        for ch in el:
            tag = ch.tag.split("}")[-1].lower()
            try:
                val = float((ch.text or "0").strip())
            except ValueError:
                continue
            unit = ch.attrib.get("Units", "").lower()
            if tag == "cpuusage":
                cpu += val / {"us": 1e6, "ms": 1e3, "s": 1}.get(unit, 1e6)
            elif tag == "diskusage":
                disk += val * {"kb": 1024, "mb": 1 << 20}.get(unit, 1)
        rec = out.setdefault(os.path.expandvars(name).lower(), {"cpu": 0.0, "disk": 0.0})
        rec["cpu"] += cpu
        rec["disk"] += disk
    return out


def boot_impact(folder=STARTUP_INFO_DIR):
    """Measured cost of each program at the last sign-in: ({path: {"cpu", "disk"}}, file time),
    or (None, reason) when it can't be read (the folder needs administrator rights)."""
    try:
        files = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".xml")]
    except PermissionError:
        return None, "admin"
    except OSError:
        return None, "missing"
    sid = _user_sid()
    mine = [f for f in files if sid and os.path.basename(f).upper().startswith(sid.upper())] or files
    for f in sorted(mine, key=os.path.getmtime, reverse=True):
        try:
            with open(f, "rb") as fh:
                data = parse_startup_info(fh.read())
            return data, os.path.getmtime(f)
        except PermissionError:
            return None, "admin"
        except Exception:
            continue                      # damaged file: try the boot before
    return None, "missing"


def impact_level(m):
    """Task Manager's rule: High over 1 s of CPU or 3 MB of disk; Low under 0.3 s and 300 KB."""
    if not m:
        return ""
    if m["cpu"] > 1 or m["disk"] > 3 << 20:
        return "High"
    if m["cpu"] >= 0.3 or m["disk"] >= 300 << 10:
        return "Medium"
    return "Low"


def match_impact(e, impact):
    """The measurement for a startup entry: by its program's full path, else its file name."""
    if not impact:
        return None
    exe = os.path.expandvars(e.get("target") or "").lower()
    if exe in impact:
        return impact[exe]
    base = os.path.basename(exe)
    hits = [v for k, v in impact.items() if base and os.path.basename(k) == base]
    if not hits:
        return None
    return {"cpu": sum(h["cpu"] for h in hits), "disk": sum(h["disk"] for h in hits)}


def startup_delays():
    """{entry id: delay in seconds} for the delayed starts this app set up."""
    script = ("$ErrorActionPreference='SilentlyContinue'; $out=@(); "
              f"foreach($t in @(Get-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)})){{"
              " $d=''; if($t.Triggers.Count){$d=[string]$t.Triggers[0].Delay};"
              " $out+=[pscustomobject]@{desc=[string]$t.Description;delay=$d}};"
              " ConvertTo-Json -InputObject $out -Compress")
    try:
        rc, out, _err = _powershell(script, timeout=60)
        items = json.loads(out or "[]")
    except (OSError, subprocess.TimeoutExpired, ValueError):
        return {}
    found = {}
    for it in items if isinstance(items, list) else [items]:
        m = re.search(r"startup-id:([0-9a-f]{16})", str(it.get("desc", "")))
        d = re.fullmatch(r"PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?", str(it.get("delay", "")))
        if m and d:
            found[m.group(1)] = int(d.group(1) or 0) * 3600 + int(d.group(2) or 0) * 60 + int(d.group(3) or 0)
    return found


def set_startup_delay(e, seconds):
    """Start the entry `seconds` after you sign in, instead of straight away: its normal entry
    is switched off (Task Manager's switch) and a Task Scheduler task starts it later.
    seconds=0 removes the delay and switches the normal entry back on."""
    name = _startup_task_name(e)
    if seconds:
        exe, args = _startup_command_parts(e)
        if not exe:
            raise RuntimeError("couldn't tell which program this entry starts")
        arg = f" -Argument {_ps_quote(args)}" if args else ""
        script = (
            "$ErrorActionPreference='Stop'; $u=\"$env:USERDOMAIN\\$env:USERNAME\";"
            f" $a=New-ScheduledTaskAction -Execute {_ps_quote(exe)}{arg};"
            " $t=New-ScheduledTaskTrigger -AtLogOn -User $u;"
            f" $t.Delay='PT{int(seconds)}S';"
            " $p=New-ScheduledTaskPrincipal -UserId $u -LogonType Interactive -RunLevel Limited;"
            # no time limit: Task Scheduler would otherwise stop a long-running app after 72 hours
            " $s=New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries"
            " -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew;"
            f" Register-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName {_ps_quote(name)}"
            f" -Description {_ps_quote(f'Started after sign-in by {APP_NAME}. startup-id:' + e['id'])}"
            " -Action $a -Trigger $t -Principal $p -Settings $s -Force | Out-Null")
        rc, out, err = _powershell(script, timeout=60)
        if rc != 0:
            raise RuntimeError((err or out or "Task Scheduler refused the task")[:300])
        set_startup_enabled(e, False)
        e["delay"] = int(seconds)
    else:
        rc, out, err = _powershell(
            "$ErrorActionPreference='Stop';"
            f" Unregister-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName {_ps_quote(name)}"
            " -Confirm:$false", timeout=60)
        if rc != 0 and "No MSFT_ScheduledTask objects found" not in (err + out):
            raise RuntimeError((err or out or "Task Scheduler refused")[:300])
        e["delay"] = 0


def fmt_delay(seconds):
    return f"{seconds // 60} min" if seconds % 60 == 0 else f"{seconds} s"


def set_startup_enabled(e, enabled):
    """Turn a startup entry on or off exactly the way Task Manager does."""
    if enabled:
        data = b"\x02" + b"\x00" * 11
    else:
        ft = int((time.time() + 11644473600) * 10_000_000)         # now, as a Windows FILETIME
        data = b"\x03\x00\x00\x00" + ft.to_bytes(8, "little")
    with winreg.CreateKeyEx(e["hive"], _APPROVED + "\\" + e["sub"], 0,
                            winreg.KEY_SET_VALUE | winreg.KEY_WOW64_64KEY) as k:
        winreg.SetValueEx(k, e["key"], 0, winreg.REG_BINARY, data)
    e["enabled"] = enabled


# --------------------------------------------------------------------------
# Junk finder (backend). STRICTLY READ-ONLY: it only lists folders, reads file
# sizes/dates and reads the registry. Nothing here deletes, moves or edits.
# --------------------------------------------------------------------------
JUNK_LARGE_MIN = 500 * 1024 * 1024          # "large" = 500 MB or more
JUNK_LARGE_AGE = 180 * 86400                # ...and not touched for 6 months
JUNK_INSTALLER_AGE = 60 * 86400             # installers older than 60 days
JUNK_INSTALLER_MIN = 1024 * 1024
JUNK_CACHE_MIN = 256 * 1024                 # ignore cache folders under 256 KB
JUNK_NODE_MIN = 20 * 1024 * 1024            # node_modules folders worth mentioning
JUNK_DUP_MIN = 1024 * 1024                  # duplicates: files of 1 MB or more...
JUNK_DUP_MAX = 2 * 1024 ** 3                # ...and at most 2 GB (each candidate is read in full)
OFFLINE_ATTRS = 0x1000 | 0x40000 | 0x400000  # cloud-only placeholder files (OneDrive etc.)
# folders on any drive whose big, old files are game or app data, not junk
JUNK_DATA_DIRS = {"steamapps", "steamlibrary", "xboxgames", "windowsapps", "epic games", "riot games",
                  "gog games", "gog galaxy", "origin games", "ea games", "battle.net", "ubisoft game launcher",
                  "wsl", "docker", ".vagrant.d", "virtualbox vms", "hyper-v"}
# top-level folders skipped on drives other than the Windows drive
JUNK_OTHER_ROOT_SKIP = {"program files", "program files (x86)", "windows", "programdata", "recovery",
                        "$windows.~bt", "$windows.~ws", "msocache"}

# never entered at any depth
JUNK_PRUNE = {"system volume information", "$recycle.bin"}
# top-level folders of the drive that are excluded or handled separately
JUNK_ROOT_SKIP = {"windows", "recovery", "system volume information", "$recycle.bin", "program files",
                  "program files (x86)", "programdata", "users", "windows.old", "perflogs", "boot",
                  "documents and settings", "$windows.~bt", "$windows.~ws", "$winreagent", "config.msi",
                  "msocache", "efi"}
INSTALLER_EXT = {".msi", ".msix", ".msixbundle", ".appx", ".appxbundle", ".exe"}
INSTALLER_NAME_RE = re.compile(r"setup|install|installer|_x64|x64|x86|win64|win32|amd64|offline|update", re.I)
INSTALLER_STOP = {"setup", "install", "installer", "installers", "offline", "full", "web", "stub", "latest",
                  "release", "final", "windows", "win", "win32", "win64", "amd64", "x64", "x86", "msi", "exe",
                  "for", "and", "the", "en", "us", "x32", "64bit", "32bit", "universal", "stable", "client"}
LARGE_SAFE_EXT = {".tmp", ".dmp", ".mdmp", ".hdmp", ".log", ".etl", ".chk", ".old"}
LARGE_NOTES = {
    ".iso": "disc image - fine to delete if you no longer need to install from it",
    ".img": "disk image - check before deleting",
    ".vhd": "virtual hard disk - may hold a whole virtual machine", ".vhdx": "virtual hard disk - may hold a whole virtual machine",
    ".vmdk": "virtual machine disk - may hold a whole virtual machine", ".vdi": "virtual machine disk - may hold a whole virtual machine",
    ".ova": "virtual machine export - check before deleting",
    ".pst": "Outlook mail archive - may be your only copy of old email", ".ost": "Outlook offline mail cache",
    ".wim": "Windows image file - check before deleting",
    ".zip": "archive - may be a backup", ".7z": "archive - may be a backup", ".rar": "archive - may be a backup",
    ".bak": "backup file - may be your only backup",
    ".mp4": "video", ".mkv": "video", ".mov": "video", ".avi": "video",
}
JUNK_SKIP_NAMES = {"pagefile.sys", "hiberfil.sys", "swapfile.sys", "dumpstack.log.tmp"}
JUNK_STD_PROFILE = {"desktop", "documents", "downloads", "music", "pictures", "videos", "appdata", "links",
                    "favorites", "contacts", "saved games", "searches", "3d objects", "application data",
                    "cookies", "local settings", "my documents", "nethood", "printhood", "recent",
                    "sendto", "start menu", "templates", "ntuser.dat"}
# folders that belong to Windows, hardware drivers or shared components - never reported as leftovers
JUNK_SKIP_ANY = {"microsoft", "microsoft shared", "windows", "windowsapps", "common files", "packages",
                 "temp", "tmp", "programs", "package cache", "d3dscache", "crashdumps", "history", "comms",
                 "connecteddevicesplatform", "publishers", "placeholdertilelogofolder", "tempstate",
                 "virtualstore", "application data", "nvidia", "nvidia corporation", "intel", "amd",
                 "realtek", "qualcomm", "synaptics", "dolby", "windows nt", "windows defender",
                 "windows mail", "windows media player", "windows photo viewer", "windows portable devices",
                 "windows security", "windowspowershell", "internet explorer", "modifiablewindowsapps",
                 "reference assemblies", "msbuild", "dotnet", "uninstall information", "ssh", "usoprivate",
                 "usoshared", "desktop.ini", "onedrive", "diagnostics", "speech", "elevateddiagnostics",
                 "clipchamp", "oracle", "mozilla", "google"}
JUNK_NAME_STOP = {"microsoft", "windows", "inc", "corporation", "corp", "ltd", "llc", "software", "the"}


def _jnorm(text):
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _jkey(path):
    return os.path.normcase(os.path.abspath(path))


def _reparse(entry, st):
    return entry.is_symlink() or bool(getattr(st, "st_file_attributes", 0) & REPARSE_POINT)


def junk_index(programs):
    """Lookup tables from the installed-program list, used to cross-check every finding."""
    names = {}
    for e in programs:
        for raw in (e["name"], e.get("publisher", "")):
            n = _jnorm(raw)
            if len(n) >= 3 and n not in JUNK_NAME_STOP:
                names.setdefault(n, raw)
    locs = [_jkey(e["location"]) for e in programs if e.get("location")]
    return {"names": names, "locs": locs}


def junk_known_program(name, path, idx):
    """Does a folder/installer name match something currently installed? -> display name or None."""
    n = _jnorm(name)
    if path:
        k = _jkey(path)
        for loc in idx["locs"]:
            if loc == k or loc.startswith(k + os.sep) or k.startswith(loc + os.sep):
                return "an installed program"
    if len(n) < 3:
        return None
    for cand, raw in idx["names"].items():
        if n == cand:
            return raw
        if len(n) >= 4 and n in cand:
            return raw
        if len(cand) >= 4 and cand in n:
            return raw
    return None


def junk_installer_match(stem, idx):
    words = [w for w in re.split(r"[^A-Za-z0-9]+", stem) if w]
    for w in words:
        lw = w.lower()
        if len(lw) < 4 or lw in INSTALLER_STOP or re.fullmatch(r"v?\d[\d.]*", lw):
            continue
        for cand, raw in idx["names"].items():
            if lw == cand or lw in cand or (len(cand) >= 4 and cand in lw):
                return raw
    return None


def junk_dir_info(path, cancel=None):
    """(bytes, files, has_program_files, only_junk_files). Never follows links; read-only."""
    total = files = 0
    has_exec, only_junk = False, True
    junk_ext = {".log", ".tmp", ".cache", ".dmp", ".etl", ".old", ".bak"}
    stack = [path]
    while stack:
        if cancel is not None and cancel.is_set():
            break
        d = stack.pop()
        try:
            with os.scandir(d) as it:
                for e in it:
                    try:
                        st = e.stat(follow_symlinks=False)
                        if _reparse(e, st):
                            continue
                        if e.is_dir(follow_symlinks=False):
                            stack.append(e.path)
                        else:
                            total += st.st_size
                            files += 1
                            ext = os.path.splitext(e.name)[1].lower()
                            if ext in (".exe", ".dll", ".sys"):
                                has_exec = True
                            if ext not in junk_ext:
                                only_junk = False
                    except OSError:
                        continue
        except OSError:
            continue
    return total, files, has_exec, (only_junk and files > 0)


def steam_folder():
    """Where Steam is installed (from the registry), or None."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Valve\Steam") as k:
            path = os.path.normpath(winreg.QueryValueEx(k, "SteamPath")[0])
        return path if os.path.isdir(path) else None
    except (OSError, TypeError):
        return None


def junk_cache_targets(ctx):
    """Known cache / temp locations: (path, label, verdict, reason, kind). kind is folder or
    file. Only places that exist are returned; nothing is opened or read here."""
    out = []
    loc, roam, user, pd, win, drive = (ctx["local"], ctx["roaming"], ctx["user"], ctx["programdata"],
                                       ctx["windir"], ctx["drive"])
    safe_rebuild = "rebuilt automatically the next time the program needs it"
    disk_cleanup = ("left by a Windows upgrade - remove it with Windows' own Disk Cleanup "
                    "(Clean up system files), not by hand")

    def add(path, label, verdict="safe", reason=safe_rebuild):
        if os.path.isdir(path):
            out.append((path, label, verdict, reason, "folder"))

    def add_file(path, label, verdict, reason):
        if os.path.isfile(path):
            out.append((path, label, verdict, reason, "file"))

    # Windows
    add(os.path.join(loc, "Temp"), "Temp files (your account)", "safe",
        "temporary files; anything still in use is skipped when cleaning")
    add(os.path.join(win, "Temp"), "Windows temp files", "safe",
        "temporary files Windows and installers left behind; anything in use is skipped when cleaning")
    add(os.path.join(loc, "Microsoft", "Windows", "INetCache"), "Internet cache (Windows)")
    add(os.path.join(loc, "Microsoft", "Windows", "WER"), "Windows error reports", "safe", "old crash reports")
    add(os.path.join(pd, "Microsoft", "Windows", "WER"), "Windows error reports (all users)", "safe",
        "old crash reports kept for every account")
    add(os.path.join(loc, "CrashDumps"), "Crash dumps", "safe", "old crash dump files")
    add(os.path.join(win, "Minidump"), "Crash minidumps", "safe",
        "small dump files from old blue-screen crashes; only useful for diagnosing those crashes")
    add(os.path.join(win, "LiveKernelReports"), "Live kernel reports", "safe",
        "diagnostic dumps Windows saved when a driver hung; only useful for diagnosing that")
    add_file(os.path.join(win, "MEMORY.DMP"), "Full memory dump", "safe",
             "written after a blue-screen crash; only useful for diagnosing that crash")
    add(os.path.join(win, "SoftwareDistribution", "Download"), "Windows Update downloads", "safe",
        "update files Windows has already used; it downloads them again if it ever needs them")
    add(os.path.join(win, "ServiceProfiles", "NetworkService", "AppData", "Local", "Microsoft", "Windows",
                     "DeliveryOptimization", "Cache"), "Delivery Optimization cache", "safe",
        "update pieces Windows shares with other PCs; it clears and refills this on its own")
    add(os.path.join(loc, "Microsoft", "Windows", "Explorer"), "Thumbnail and icon cache", "safe",
        "small preview pictures File Explorer rebuilds as you browse")
    add(os.path.join(loc, "D3DSCache"), "DirectX shader cache")
    # graphics drivers
    add(os.path.join(loc, "NVIDIA", "DXCache"), "NVIDIA DirectX shader cache")
    add(os.path.join(loc, "NVIDIA", "GLCache"), "NVIDIA OpenGL shader cache")
    add(os.path.join(loc, "AMD", "DxCache"), "AMD DirectX shader cache")
    add(os.path.join(loc, "AMD", "DxcCache"), "AMD shader compiler cache")
    add(os.path.join(loc, "AMD", "GLCache"), "AMD OpenGL shader cache")
    add(os.path.join(pd, "NVIDIA Corporation", "Downloader"), "NVIDIA driver downloads", "safe",
        "driver packages the NVIDIA app downloaded; the installed driver doesn't use them")
    for name in ("NVIDIA", "AMD"):
        add(os.path.join(drive, name), f"{name} driver installer files", "safe",
            "files the driver installer unpacked before installing; the installed driver doesn't use them")
    add(os.path.join(drive, "Intel"), "Intel installer files", "unsure",
        "usually files and logs Intel's installers unpacked, but some Intel tools keep data here")
    # browsers
    for browser, ud in (("Chrome", os.path.join(loc, "Google", "Chrome", "User Data")),
                        ("Edge", os.path.join(loc, "Microsoft", "Edge", "User Data")),
                        ("Brave", os.path.join(loc, "BraveSoftware", "Brave-Browser", "User Data")),
                        ("Vivaldi", os.path.join(loc, "Vivaldi", "User Data"))):
        for prof in chromium_profiles(ud):
            for sub in ("Cache", "Code Cache", "GPUCache"):
                add(os.path.join(prof, sub), f"{browser} {sub.lower()} ({os.path.basename(prof)})")
    for opera in ("Opera Stable", "Opera GX Stable"):
        for sub in ("Cache", "Code Cache", "GPUCache"):
            add(os.path.join(loc, "Opera Software", opera, sub), f"{opera.replace(' Stable', '')} {sub.lower()}")
    ffp = os.path.join(loc, "Mozilla", "Firefox", "Profiles")
    if os.path.isdir(ffp):
        for name in sorted(os.listdir(ffp)):
            add(os.path.join(ffp, name, "cache2"), "Firefox cache")
    # apps
    for app_name in ("discord", "Slack", "Code", "Microsoft Teams"):
        for sub in ("Cache", "Code Cache", "GPUCache"):
            add(os.path.join(roam, app_name, sub), f"{app_name} {sub.lower()}")
    for teams in sorted(glob.glob(os.path.join(loc, "Packages", "MSTeams_*", "LocalCache", "Microsoft",
                                               "MSTeams", "EBWebView", "Default", "Cache"))):
        add(teams, "Teams cache")
    add(os.path.join(loc, "Spotify", "Data"), "Spotify cache", "safe",
        "songs Spotify cached for streaming; downloaded playlists are kept elsewhere")
    steam = steam_folder()
    if steam:
        add(os.path.join(steam, "appcache", "httpcache"), "Steam web cache")
        add(os.path.join(steam, "steamapps", "shadercache"), "Steam shader cache", "safe",
            "games rebuild their shaders, which can make the next launch of each game slower")
    for sub in ("Media Cache Files", "Media Cache"):
        add(os.path.join(roam, "Adobe", "Common", sub), f"Adobe {sub.lower()}")
    # developer tools
    add(os.path.join(loc, "pip", "Cache"), "pip download cache")
    add(os.path.join(loc, "npm-cache"), "npm cache")
    add(os.path.join(loc, "Yarn", "Cache"), "Yarn cache")
    add(os.path.join(loc, "pnpm", "store"), "pnpm store", "safe",
        "packages pnpm shares between projects; it downloads them again when a project needs them")
    add(os.path.join(loc, "NuGet", "v3-cache"), "NuGet cache")
    add(os.path.join(loc, "go-build"), "Go build cache")
    add(os.path.join(user, ".gradle", "caches"), "Gradle cache")
    add(os.path.join(user, ".cargo", "registry", "cache"), "Cargo download cache")
    for conda in (".conda", "anaconda3", "miniconda3"):
        add(os.path.join(user, conda, "pkgs"), f"Conda package cache ({conda})")
    add(os.path.join(roam, "Code", "CachedExtensionVSIXs"), "VS Code extension downloads")
    for jb in sorted(glob.glob(os.path.join(loc, "JetBrains", "*", "caches"))):
        add(jb, f"JetBrains cache ({os.path.basename(os.path.dirname(jb))})")
    add(os.path.join(user, ".cache"), "User .cache folder")
    add(os.path.join(user, ".m2", "repository"), "Maven library cache", "unsure",
        "libraries Maven downloaded; it fetches them again, but builds without internet would fail")
    add(os.path.join(loc, "Docker", "wsl"), "Docker disk", "unsure",
        "holds your Docker images and containers - clean it up from Docker itself")
    # installers and upgrades
    add(os.path.join(pd, "Package Cache"), "Installer package cache", "unsure",
        "Windows uses these to repair or uninstall programs - removing them can break later repairs")
    add(os.path.join(drive, "Windows.old"), "Previous Windows installation (Windows.old)", "unsure",
        "needed to roll back a Windows upgrade - remove it with Windows' own Disk Cleanup, not by hand")
    for name in ("$Windows.~BT", "$Windows.~WS", "$WinREAgent", "ESD"):
        add(os.path.join(drive, name), f"Windows upgrade leftovers ({name})", "unsure", disk_cleanup)
    return out


class _RecycleInfo(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.c_uint32), ("i64Size", ctypes.c_int64), ("i64NumItems", ctypes.c_int64)]


def recycle_bin_size(root):
    """(bytes, items) in the Recycle Bin of one drive, asked from Windows; (0, 0) if unknown."""
    try:
        info = _RecycleInfo(ctypes.sizeof(_RecycleInfo), 0, 0)
        if ctypes.windll.shell32.SHQueryRecycleBinW(ctypes.c_wchar_p(root), ctypes.byref(info)) == 0:
            return max(0, info.i64Size), max(0, info.i64NumItems)
    except Exception:
        pass
    return 0, 0


def junk_fixed_drives():
    """Roots of the PC's fixed (built-in) drives, like ['C:\\', 'D:\\']."""
    out = []
    try:
        k32 = ctypes.windll.kernel32
        mask = k32.GetLogicalDrives()
        for i in range(26):
            if mask >> i & 1:
                root = f"{chr(65 + i)}:\\"
                if k32.GetDriveTypeW(ctypes.c_wchar_p(root)) == 3:          # DRIVE_FIXED
                    out.append(root)
    except Exception:
        pass
    return out or [(os.environ.get("SystemDrive") or "C:") + "\\"]


def _file_hash(path, limit=None):
    """SHA-256 of a file (or of its first limit bytes). Opens it read-only."""
    h = hashlib.sha256()
    left = limit
    with open(path, "rb") as fh:
        while left is None or left > 0:
            chunk = fh.read(1 << 20 if left is None else min(1 << 20, left))
            if not chunk:
                break
            h.update(chunk)
            if left is not None:
                left -= len(chunk)
    return h.digest()


def junk_duplicates(cands, claimed, cancel, progress):
    """Extra copies among same-size files: files are only read when another has exactly the
    same size, first 64 KB, then in full. The oldest copy counts as the original."""
    items, groups = [], [g for g in cands.values() if len(g) > 1]
    for n, group in enumerate(groups):
        if cancel.is_set():
            break
        progress(f"Comparing possible duplicates... {n + 1:,} of {len(groups):,}", None)
        by_head = {}
        for path, mtime in group:
            try:
                by_head.setdefault(_file_hash(path, 65536), []).append((path, mtime))
            except OSError:
                continue
        for same_head in by_head.values():
            if len(same_head) < 2:
                continue
            by_full = {}
            for path, mtime in same_head:
                if cancel.is_set():
                    break
                try:
                    by_full.setdefault(_file_hash(path), []).append((path, mtime))
                except OSError:
                    continue
            for copies in by_full.values():
                if len(copies) < 2:
                    continue
                copies.sort(key=lambda pm: pm[1])
                orig = copies[0][0]
                for path, _m in copies[1:]:
                    if _jkey(path) in claimed:
                        continue
                    size = os.path.getsize(path)
                    same = "the same folder" if os.path.dirname(path) == os.path.dirname(orig) \
                        else os.path.dirname(orig)
                    items.append({"cat": "Duplicate", "path": path, "size": size, "files": 1, "kind": "file",
                                  "verdict": "unsure", "name": os.path.basename(path),
                                  "reason": f"same content as {os.path.basename(orig)} in {same} "
                                            "(the older copy) - check you don't need both",
                                  "where": "duplicate"})
    return items


def junk_leftovers(ctx, idx, cancel, progress):
    """Folders left behind by programs that are no longer installed (cross-checked against the registry)."""
    items = []
    spots = []
    for pf in ctx["pf"]:
        spots.append((pf, "Program Files"))
    spots += [(ctx["local"], "AppData\\Local"), (os.path.join(ctx["local"], "Programs"), "AppData\\Local\\Programs"),
              (ctx["roaming"], "AppData\\Roaming"), (ctx["programdata"], "ProgramData"),
              (ctx["user"], "User profile")]
    for base, where in spots:
        if cancel.is_set():
            break
        try:
            names = sorted(os.listdir(base))
        except OSError:
            continue
        progress(f"Checking {where}...", None)
        for name in names:
            if cancel.is_set():
                break
            low = name.lower()
            path = os.path.join(base, name)
            if not os.path.isdir(path) or os.path.islink(path):
                continue
            if low in JUNK_SKIP_ANY or low.startswith(("microsoft", "windows", "onedrive")):
                continue
            if where == "User profile" and low in JUNK_STD_PROFILE:
                continue
            if where == "AppData\\Local" and low == "programs":
                continue
            if junk_known_program(name, path, idx):
                continue
            size, files, has_exec, only_junk = junk_dir_info(path, cancel)
            if where == "Program Files":
                if not has_exec:
                    verdict, why = "safe", ("no program files inside - only leftovers, and no installed program "
                                            "matches this folder")
                else:
                    verdict, why = "unsure", ("holds program files but no installed program matches it - could be a "
                                              "portable app, a Store/unlisted install, or a real leftover")
            elif files == 0 or only_junk:
                verdict, why = "safe", ("empty or only logs/temp files, and no installed program matches this folder"
                                        if files else "empty folder, and no installed program matches it")
            else:
                verdict, why = "unsure", ("no installed program matches this folder, but it holds data that may be "
                                          "settings or save files - back up first if in doubt")
            items.append({"cat": "Leftover folder", "path": path, "size": size, "files": files, "name": name,
                          "kind": "folder", "verdict": verdict, "reason": why, "where": where})
    return items


def junk_walk(ctx, idx, claimed, cancel, progress, now, stats, dups=None):
    """Old installers, large unused files and old node_modules folders: in your user folder and
    the non-system folders of the Windows drive, and on every other chosen drive (skipping
    program and game folders). dups, a dict, collects same-size candidates for duplicates."""
    items = []
    sysdrive = _jkey(ctx["drive"])
    roots = []
    for drv in ctx["drives"]:
        own = _jkey(drv) == sysdrive
        if own:
            roots.append(ctx["user"])
        skip = JUNK_ROOT_SKIP if own else (JUNK_OTHER_ROOT_SKIP | JUNK_PRUNE)
        try:
            for name in sorted(os.listdir(drv)):
                full = os.path.join(drv, name)
                if name.lower() not in skip and os.path.isdir(full) and not os.path.islink(full):
                    roots.append(full)
        except OSError:
            pass
    stack = list(reversed(roots))
    appdata = _jkey(os.path.dirname(ctx["local"]))
    dl = _jkey(os.path.join(ctx["user"], "Downloads"))
    dup_roots = [_jkey(os.path.join(ctx["user"], n)) for n in ("Downloads", "Desktop", "Documents")]
    last = time.time()
    while stack:
        if cancel.is_set():
            break
        d = stack.pop()
        try:
            with os.scandir(d) as it:
                entries = list(it)
        except OSError:
            continue
        dk = _jkey(d)
        dup_here = (dups is not None and any(dk == r or dk.startswith(r + os.sep) for r in dup_roots)
                    and not any(g in dk for g in ("\\my games", "\\saved games", "\\savegames")))
        for e in entries:
            try:
                st = e.stat(follow_symlinks=False)
                if _reparse(e, st):
                    continue
                low = e.name.lower()
                if e.is_dir(follow_symlinks=False):
                    k = _jkey(e.path)
                    if low in JUNK_PRUNE or low in JUNK_DATA_DIRS or k == appdata or k in claimed:
                        continue
                    if low == "node_modules":             # never walked into: only measured if old
                        days = int((now - st.st_mtime) // 86400)
                        if days * 86400 >= JUNK_LARGE_AGE:
                            size, files, _x, _y = junk_dir_info(e.path, cancel)
                            if size >= JUNK_NODE_MIN:
                                project = os.path.basename(d)
                                items.append({"cat": "Cache / temp", "path": e.path, "size": size, "files": files,
                                              "kind": "folder", "verdict": "safe",
                                              "name": f"node_modules ({project})",
                                              "reason": f"packages a project downloaded, untouched for {days} days "
                                                        "- running npm install in the project brings them back",
                                              "where": f"untouched {days} days"})
                        continue
                    stack.append(e.path)
                    continue
                stats["files"] += 1
                if time.time() - last > 0.4:
                    last = time.time()
                    progress(f"{stats['files']:,} files checked · now on {d[:2]}", None)
                if low in JUNK_SKIP_NAMES or getattr(st, "st_file_attributes", 0) & OFFLINE_ATTRS:
                    continue
                ext = os.path.splitext(low)[1]
                size = st.st_size
                age = now - st.st_mtime
                if dup_here and JUNK_DUP_MIN <= size <= JUNK_DUP_MAX:
                    dups.setdefault(size, []).append((e.path, st.st_mtime))
                in_dl = dk == dl or dk.startswith(dl + os.sep)
                stem = os.path.splitext(e.name)[0]
                if (ext in INSTALLER_EXT and size >= JUNK_INSTALLER_MIN and age >= JUNK_INSTALLER_AGE
                        and (ext != ".exe" or in_dl or INSTALLER_NAME_RE.search(stem))):
                    match = junk_installer_match(stem, idx)
                    if match:
                        v, why = "safe", f"'{match}' is already installed, so this installer is no longer needed"
                    else:
                        v, why = "unsure", ("no installed program matches this installer - keep it if you may "
                                            "need to reinstall, or it could be a portable app")
                    items.append({"cat": "Old installer", "path": e.path, "size": size, "files": 1,
                                  "kind": "file", "verdict": v, "reason": why, "name": e.name,
                                  "where": f"{int(age // 86400)} days old"})
                elif size >= JUNK_LARGE_MIN and max(now - st.st_mtime, 0) >= JUNK_LARGE_AGE \
                        and now - max(st.st_mtime, st.st_atime) >= JUNK_LARGE_AGE:
                    if ext in LARGE_SAFE_EXT:
                        v, why = "safe", "log/temp/dump file that Windows or programs recreate when needed"
                    else:
                        v = "unsure"
                        why = ("not opened in 6+ months - " + LARGE_NOTES.get(ext, "only you know whether you still need it"))
                    items.append({"cat": "Large unused file", "path": e.path, "size": size, "files": 1,
                                  "kind": "file", "verdict": v, "reason": why, "name": e.name,
                                  "where": f"untouched {int((now - max(st.st_mtime, st.st_atime)) // 86400)} days"})
            except OSError:
                continue
    return items


JUNK_CAT_ORDER = {"Cache / temp": 0, "Recycle Bin": 1, "Old installer": 2, "Leftover folder": 3,
                  "Large unused file": 4, "Duplicate": 5}
# single files that Deep scan offers to send to the Recycle Bin (one at a time, after asking)
JUNK_RECYCLABLE = {"Old installer", "Large unused file", "Duplicate"}


def scan_junk(ctx, programs, cancel, progress, now=None, partial=None):
    """Full read-only scan. progress(text, fraction|None); partial(items so far), if given, is
    called after each part so results can show up while the rest runs. Returns (items, stats).
    Caches, leftovers and the system folders are only looked at when the Windows drive is
    among ctx['drives']; installers, large files and duplicates on every chosen drive."""
    now = now or time.time()
    idx = junk_index(programs)
    stats = {"files": 0, "cancelled": False}
    items = []
    claimed = {_jkey(os.path.dirname(ctx["local"]))}
    sys_chosen = any(_jkey(d) == _jkey(ctx["drive"]) for d in ctx["drives"])
    n = [0]

    def publish():
        for it in items:
            if "id" not in it:
                it["id"] = f"j{n[0]}"
                n[0] += 1
        if partial:
            partial(list(items))

    if sys_chosen:
        progress("Looking for cache and temp clutter...", 0.05)
        for path, label, verdict, reason, kind in junk_cache_targets(ctx):
            if cancel.is_set():
                break
            if kind == "file":
                try:
                    size, files = os.path.getsize(path), 1
                except OSError:
                    continue
            else:
                size, files, _x, _y = junk_dir_info(path, cancel)
            claimed.add(_jkey(path))
            if size >= JUNK_CACHE_MIN or verdict == "unsure":
                items.append({"cat": "Cache / temp", "path": path, "size": size, "files": files, "kind": kind,
                              "verdict": verdict, "reason": reason, "where": label, "name": label})
    for drv in ctx["drives"]:
        size, count = recycle_bin_size(drv)
        if size >= JUNK_CACHE_MIN:
            items.append({"cat": "Recycle Bin", "path": os.path.join(drv, "$Recycle.Bin"), "size": size,
                          "files": count, "kind": "recycle", "verdict": "safe",
                          "name": f"Recycle Bin ({drv[:2]})",
                          "reason": f"{count:,} file(s) you already deleted; emptying the Recycle Bin "
                                    "removes them for good", "where": drv[:2]})
    publish()
    if sys_chosen and not cancel.is_set():
        progress("Cross-checking leftover folders against installed programs...", 0.2)
        left = junk_leftovers(ctx, idx, cancel, progress)
        items += left
        for it in left:
            claimed.add(_jkey(it["path"]))
        publish()
    progress("Scanning your files for old installers and large unused files...", 0.35)
    dups = {}
    items += junk_walk(ctx, idx, claimed, cancel, progress, now, stats, dups if sys_chosen else None)
    publish()
    if dups and not cancel.is_set():
        progress("Comparing possible duplicates...", 0.9)
        taken = {_jkey(i["path"]) for i in items}
        items += junk_duplicates(dups, taken, cancel, progress)
    stats["cancelled"] = cancel.is_set()
    items.sort(key=lambda i: (JUNK_CAT_ORDER.get(i["cat"], 9), -i["size"]))
    publish()
    return items, stats


def junk_context(drives=None):
    """Where things are on this PC. drives: the drive roots to search (default: Windows' own)."""
    drive = (os.environ.get("SystemDrive") or "C:") + "\\"
    user = os.environ.get("USERPROFILE") or os.path.expanduser("~")
    return {"drive": drive, "user": user, "drives": list(drives or [drive]),
            "windir": os.environ.get("SystemRoot") or os.path.join(drive, "Windows"),
            "local": os.environ.get("LOCALAPPDATA") or os.path.join(user, "AppData", "Local"),
            "roaming": os.environ.get("APPDATA") or os.path.join(user, "AppData", "Roaming"),
            "programdata": os.environ.get("ProgramData") or os.path.join(drive, "ProgramData"),
            "pf": [x for x in dict.fromkeys([os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")])
                   if x]}


def junk_verdict_text(v):
    return "Safe to remove" if v == "safe" else "Unsure to delete"


def build_cleanup_plan(items, ticked, drive="C:\\"):
    """Numbered, checklist-style plan for the user to approve. Pure text - nothing is executed."""
    def line(it):
        mark = "[x]" if it["id"] in ticked else "[ ]"
        note = junk_verdict_text(it["verdict"]).lower()
        return (f"   {mark} {it['path']}\n         {fmt_mb(it['size'])}  -  {note}: {it['reason']}")

    def total(rows):
        return fmt_mb(sum(i["size"] for i in rows))

    def cnt(n):
        return f"{n} item" + ("" if n == 1 else "s")

    safe = [i for i in items if i["verdict"] == "safe"]
    unsure = [i for i in items if i["verdict"] != "safe"]
    chosen = [i for i in items if i["id"] in ticked]
    out = ["CLEANUP PLAN - for your approval. NOTHING has been deleted or moved.",
           f"Scanned {drive} (Windows, System Volume Information, Recovery, program and game folders were skipped).",
           f"Safe to remove: {cnt(len(safe))}, {total(safe)}.   Unsure to delete: {cnt(len(unsure))}, {total(unsure)}.",
           "[x] = included in the plan, [ ] = left alone. Tick or untick rows in the table above to change it.", ""]
    n = 0

    def step(title, rows):
        nonlocal n
        if not rows:
            return
        n += 1
        out.append(f"{n}. {title}  ({cnt(len(rows))}, {total(rows)})")
        out.extend(line(r) for r in rows)
        out.append("")

    def sel(cat, verdict):
        return [i for i in items if i["cat"] == cat and i["verdict"] == verdict]
    step("Clear cache and temp clutter - safe to remove", sel("Cache / temp", "safe"))
    step("Empty the Recycle Bin - safe to remove (these files were already deleted once)",
         sel("Recycle Bin", "safe"))
    step("Delete old installers for programs that are already installed - safe to remove", sel("Old installer", "safe"))
    step("Delete leftover folders of uninstalled programs that hold nothing but logs or are empty - safe to remove",
         sel("Leftover folder", "safe"))
    step("Delete log / dump files that are safe to remove", sel("Large unused file", "safe"))
    step("REVIEW FIRST - installers with no matching installed program (unsure to delete)", sel("Old installer", "unsure"))
    step("REVIEW FIRST - leftover folders that still hold data (unsure to delete)", sel("Leftover folder", "unsure"))
    step("REVIEW FIRST - large files you have not opened in 6+ months (unsure to delete)", sel("Large unused file", "unsure"))
    step("REVIEW FIRST - extra copies of files you also have elsewhere (unsure to delete)", sel("Duplicate", "unsure"))
    step("REVIEW FIRST - caches and system items that need care (unsure to delete)", sel("Cache / temp", "unsure"))
    n += 1
    out.append(f"{n}. When you approve: delete the [x] items by sending them to the Recycle Bin first (so you can undo), "
               "work from step 1 downwards, then re-run this scan to confirm. Empty the Recycle Bin after a few days.")
    out.append(f"   Included in the plan right now: {cnt(len(chosen))}, about {total(chosen)}.")
    return "\n".join(out)




# ---- settings ------------------------------------------------------------------------
DEFAULT_SETTINGS = {"theme": "dark", "blur": 45, "sidebar_compact": False}
BLUR_MAX_ALPHA, BLUR_MIN_ALPHA = 235, 140      # tint opacity range; the floor keeps text readable


def settings_path():
    base = os.environ.get("DRIVER_UPDATER_SETTINGS")
    if base:
        return base
    appdata = os.environ.get("APPDATA")
    return os.path.join(appdata, "ProDriverUpdater", "settings.json") if appdata else None


def _finite(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def _clean_dash(d):
    """Saved dashboard data, keeping only values of the right type (a damaged or hand-edited
    file must never stop the app or a scan)."""
    if not isinstance(d, dict):
        return None
    now = time.time()

    def when(t):
        return _finite(t) and 0 < t < now + 366 * 86400

    def count(n):
        return _finite(n) and 0 <= n < 1e18

    res = {}
    if isinstance(d.get("res"), dict):
        for key, rec in d["res"].items():
            if not isinstance(rec, dict):
                continue
            good = {}
            for name, val in rec.items():
                if name == "at":
                    if when(val):
                        good[name] = float(val)
                elif name == "err":
                    good[name] = bool(val)
                elif count(val):
                    good[str(name)] = int(val)
            key = {"pkg:VC++ Redistributable": "pkg:VC++"}.get(str(key), str(key))   # the page's old name
            res[key] = good
    out: "dict[str, typing.Any]" = {"res": res}
    cl = d.get("cleared")
    if isinstance(cl, dict):                     # notifications cleared from the bell: {title: what it said}
        out["cleared"] = {str(k)[:200]: str(v)[:600] for k, v in list(cl.items())[:60]
                          if isinstance(k, str) and isinstance(v, str)}
    for key in ("upd_hist", "free_hist", "health_hist"):
        hist = d.get(key)
        out[key] = [[float(x[0]), int(x[1])] for x in hist
                    if isinstance(x, (list, tuple)) and len(x) == 2 and when(x[0]) and count(x[1])][-20:] \
            if isinstance(hist, list) else []
    return out


def load_settings():
    data = dict(DEFAULT_SETTINGS)
    try:
        path = settings_path()
        if not path or not os.path.isfile(path):
            return data
        with open(path, "r", encoding="utf-8-sig") as fh:
            saved = json.load(fh)
    except Exception:
        return data
    if not isinstance(saved, dict):
        return data
    theme = saved.get("theme")
    if isinstance(theme, str) and theme in THEME_NAMES:
        data["theme"] = theme
    if _finite(saved.get("blur")):
        data["blur"] = max(0, min(100, int(saved["blur"])))
    if isinstance(saved.get("sidebar_compact"), bool):
        data["sidebar_compact"] = saved["sidebar_compact"]
    at = saved.get("shutdown_at")
    if isinstance(at, (int, float)) and _finite(at) and 0 < at < time.time() + SHUTDOWN_MAX_SECONDS:
        data["shutdown_at"] = float(at)
    if saved.get("shutdown_action") in ("shutdown", "restart", "sleep", "hibernate"):
        data["shutdown_action"] = saved["shutdown_action"]
    dash = _clean_dash(saved.get("dash"))
    if dash is not None:
        data["dash"] = dash
    skip = saved.get("skip")                     # {page: {row key: skipped version}}
    if isinstance(skip, dict):
        data["skip"] = {str(p)[:40]: {str(k)[:300]: str(v)[:60] for k, v in list(d.items())[:500]
                                      if isinstance(k, str) and isinstance(v, str)}
                        for p, d in list(skip.items())[:20] if isinstance(d, dict)}
    if saved.get("check_plan") in CHECK_PLANS:
        data["check_plan"] = saved["check_plan"]
    cpus = saved.get("avoid_cpus")               # logical CPUs this PC's Orbit stays off (see avoid_cpus)
    if isinstance(cpus, list):
        data["avoid_cpus"] = sorted({int(n) for n in cpus[:64]
                                     if isinstance(n, int) and not isinstance(n, bool) and 0 <= n < 1024})
    alerts = saved.get("alerts")
    if isinstance(alerts, dict):
        a = {}
        for k in ("on", "popup"):
            if isinstance(alerts.get(k), bool):
                a[k] = alerts[k]
        for k, lo, hi in (("cpu", 50, 100), ("mem", 50, 100), ("cpu_temp", 60, 110), ("gpu_temp", 60, 110)):
            if _finite(alerts.get(k)):
                a[k] = int(max(lo, min(hi, alerts[k])))
        data["alerts"] = a
    room = saved.get("orb_room")                 # {planet page: [how much narrower, shorter than the window]}
    if isinstance(room, dict):
        data["orb_room"] = {str(k)[:80]: [int(v[0]), int(v[1])] for k, v in list(room.items())[:40]
                            if isinstance(v, (list, tuple)) and len(v) == 2
                            and all(isinstance(n, int) and not isinstance(n, bool) and 0 <= n < 4000 for n in v)}
    return data


def save_settings(data):
    """Written to a temporary file first and then swapped in, so a crash or power cut in the
    middle of saving can't leave a half-written settings file."""
    try:
        path = settings_path()
        if path:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            tmp = path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(data, fh)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp, path)
    except Exception:
        pass


# ---- crash log ------------------------------------------------------------------------------
CRASH_LOG_LIMIT = 512 * 1024
_native_crash_file = None


def crash_log_path(name="crash.log"):
    base = settings_path()
    return os.path.join(os.path.dirname(base), name) if base else os.path.join(tempfile.gettempdir(), name)


def write_crash_log(where, text):
    """Append a problem report to %APPDATA%\\ProDriverUpdater\\crash.log. Never raises."""
    try:
        path = crash_log_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        if os.path.isfile(path) and os.path.getsize(path) > CRASH_LOG_LIMIT:
            with open(path, "rb") as fh:                       # keep the newest half
                fh.seek(-CRASH_LOG_LIMIT // 2, os.SEEK_END)
                tail = fh.read()
            with open(path, "wb") as fh:
                fh.write(tail)
        with open(path, "a", encoding="utf-8", errors="replace") as fh:
            fh.write(f"---- {time.strftime('%Y-%m-%d %H:%M:%S')}  version {APP_VERSION}  during {where}\n{text}\n")
    except Exception:
        pass


def install_crash_handlers():
    """Record unexpected errors (including ones in background threads and native crashes)."""
    global _native_crash_file
    sys.excepthook = lambda t, v, tb: write_crash_log("the program", "".join(traceback.format_exception(t, v, tb)))
    threading.excepthook = lambda a: write_crash_log(
        "a background task", "".join(traceback.format_exception(a.exc_type, a.exc_value, a.exc_traceback)))
    try:
        path = crash_log_path("native-crash.log")
        os.makedirs(os.path.dirname(path), exist_ok=True)
        mode = "w" if os.path.isfile(path) and os.path.getsize(path) > CRASH_LOG_LIMIT else "a"
        _native_crash_file = open(path, mode, encoding="utf-8")
        faulthandler.enable(file=_native_crash_file)
    except Exception:
        pass




DRIVE_REMOVABLE, DRIVE_FIXED = 2, 3


def list_drives():
    """Fixed (and plugged-in removable) drives with their space:
    [{letter, label, fs, total, free, used, pct, removable}]."""
    k = ctypes.windll.kernel32
    buf = ctypes.create_unicode_buffer(512)
    k.GetLogicalDriveStringsW(512, buf)
    roots = [r for r in str(buf[:]).split("\x00") if r]
    old = k.SetErrorMode(1)                     # no "insert a disk" pop-ups for empty readers
    out = []
    try:
        for root in roots:
            dtype = k.GetDriveTypeW(root)
            if dtype not in (DRIVE_FIXED, DRIVE_REMOVABLE):
                continue
            free, total = ctypes.c_ulonglong(0), ctypes.c_ulonglong(0)
            if not k.GetDiskFreeSpaceExW(root, None, ctypes.byref(total), ctypes.byref(free)):
                continue
            if not total.value:
                continue
            label, fs = ctypes.create_unicode_buffer(261), ctypes.create_unicode_buffer(261)
            k.GetVolumeInformationW(root, label, 261, None, None, None, fs, 261)
            used = total.value - free.value
            out.append({"letter": root[:2].upper(), "label": label.value, "fs": fs.value,
                        "total": total.value, "free": free.value, "used": used,
                        "pct": 100.0 * used / total.value, "removable": dtype == DRIVE_REMOVABLE})
    finally:
        k.SetErrorMode(old)
    return out




# ---- scheduled "Check everything" (a Task Scheduler task starts the app with --scheduled-check)
CHECK_TASK = "Scheduled check"
CHECK_ARG = "--scheduled-check"
CHECK_PLANS = {                       # key: (menu label, short label, New-ScheduledTaskTrigger args)
    "daily9": ("Every day at 9:00", "daily 9:00", "-Daily -At 09:00"),
    "daily13": ("Every day at 13:00", "daily 13:00", "-Daily -At 13:00"),
    "daily19": ("Every day at 19:00", "daily 19:00", "-Daily -At 19:00"),
    "weekly": ("Every Monday at 9:00", "Mondays 9:00", "-Weekly -DaysOfWeek Monday -At 09:00"),
}


def self_launch_command():
    """(program, arguments) that start this app again: the .exe, or pythonw + this script."""
    if getattr(sys, "frozen", False):
        return sys.executable, ""
    exe = sys.executable
    pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    return (pyw if os.path.isfile(pyw) else exe), subprocess.list2cmdline([os.path.abspath(__file__)])


def check_schedule():
    """The plan key of the scheduled check (read from the task), or None."""
    try:
        rc, out, _e = _powershell(
            f"(Get-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName {_ps_quote(CHECK_TASK)}"
            " -ErrorAction Stop).Description", timeout=60)
    except (OSError, subprocess.TimeoutExpired):
        return None
    m = re.search(r"plan:(\w+)", out or "") if rc == 0 else None
    return m.group(1) if m and m.group(1) in CHECK_PLANS else None


def set_check_schedule(plan):
    """Create/replace the scheduled check (plan from CHECK_PLANS) or remove it (None).
    Returns (ok, message). Runs without admin rights, as the signed-in user."""
    if plan is None:
        try:
            _powershell(f"Unregister-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName "
                        f"{_ps_quote(CHECK_TASK)} -Confirm:$false -ErrorAction SilentlyContinue", timeout=60)
        except (OSError, subprocess.TimeoutExpired) as e:
            return False, str(e)
        return True, ""
    exe, args = self_launch_command()
    args = (args + " " + CHECK_ARG).strip()
    script = (
        "$ErrorActionPreference='Stop'; $u=\"$env:USERDOMAIN\\$env:USERNAME\";"
        f" $a=New-ScheduledTaskAction -Execute {_ps_quote(exe)} -Argument {_ps_quote(args)};"
        f" $t=New-ScheduledTaskTrigger {CHECK_PLANS[plan][2]};"
        " $p=New-ScheduledTaskPrincipal -UserId $u -LogonType Interactive -RunLevel Limited;"
        " $s=New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries"
        " -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 2);"
        f" Register-ScheduledTask -TaskPath {_ps_quote(STARTUP_TASK_PATH)} -TaskName {_ps_quote(CHECK_TASK)}"
        f" -Description 'Check everything, set in {APP_NAME}. plan:{plan}'"
        " -Action $a -Trigger $t -Principal $p -Settings $s -Force | Out-Null")
    try:
        rc, out, err = _powershell(script, timeout=60)
    except (OSError, subprocess.TimeoutExpired) as e:
        return False, str(e)
    return (True, "") if rc == 0 else (False, (err or out or "Task Scheduler refused")[:300])


def app_window_open():
    """Is an Orbit window already open (another copy of the app)? Only Tk windows count, so
    another program's window that happens to be called "Orbit" isn't mistaken for this app."""
    try:
        return bool(ctypes.windll.user32.FindWindowW("TkTopLevel", APP_WINDOW_TITLE))
    except Exception:
        return False


# ==========================================================================================
# Analyze, Purge, Installers and Maintenance (design three's Mole-style tools; our own code)
# ==========================================================================================
class ScanCancelled(Exception):
    pass


class DiskNode:
    """One folder in an Analyze scan: its size (everything under it), its sub-folders and
    its largest files (kept up to KEEP_FILES; the rest only count towards the size)."""
    __slots__ = ("name", "path", "size", "kids", "files", "nfiles", "parent", "denied")
    KEEP_FILES = 40

    def __init__(self, name, path, parent=None):
        self.name, self.path, self.parent = name, path, parent
        self.size, self.kids, self.files, self.nfiles, self.denied = 0, [], [], 0, False


def _is_link(entry):
    try:
        if entry.is_symlink():
            return True
        junction = getattr(entry, "is_junction", None)
        return bool(junction and junction())
    except OSError:
        return True


def analyze_tree(root, cancel=None, progress=None):
    """Every folder under root with its total size (bytes, as the files report it).
    Links and junctions are not followed. progress(files, bytes, path) now and then;
    raises ScanCancelled if cancel is set."""
    import heapq
    top = DiskNode(root, root)
    order, stack = [], [top]
    files = total = 0
    last = time.perf_counter()
    while stack:
        node = stack.pop()
        order.append(node)
        heap = []
        try:
            it = os.scandir(node.path)
        except OSError:
            node.denied = True
            continue
        with it:
            for e in it:
                if cancel is not None and cancel.is_set():
                    raise ScanCancelled()
                try:
                    if _is_link(e):
                        continue
                    if e.is_dir(follow_symlinks=False):
                        kid = DiskNode(e.name, e.path, node)
                        node.kids.append(kid)
                        stack.append(kid)
                    else:
                        sz = e.stat(follow_symlinks=False).st_size
                        node.size += sz
                        node.nfiles += 1
                        files += 1
                        total += sz
                        item = (sz, e.name)
                        if len(heap) < DiskNode.KEEP_FILES:
                            heapq.heappush(heap, item)
                        elif sz > heap[0][0]:
                            heapq.heapreplace(heap, item)
                except OSError:
                    continue
        node.files = sorted(heap, reverse=True)
        if progress is not None and time.perf_counter() - last > 0.15:
            last = time.perf_counter()
            progress(files, total, node.path)
    for node in reversed(order):                     # sizes add up from the deepest folders
        if node.parent is not None:
            node.parent.size += node.size
    if progress is not None:
        progress(files, total, root)
    return top


# ---- Purge: rebuildable project leftovers ----------------------------------------------------
# folder name: (what it is, a file that must sit beside it for it to count, or None)
PURGE_KINDS = {
    "node_modules": ("Node packages", "package.json"),
    "target": ("Rust build", "Cargo.toml"),
    ".gradle": ("Gradle cache", None),
    "build": ("Build output", ("package.json", "build.gradle", "build.gradle.kts", "CMakeLists.txt",
                               "pyproject.toml", "setup.py", "pubspec.yaml")),
    "dist": ("Build output", ("package.json", "pyproject.toml", "setup.py", "vite.config.js", "vite.config.ts")),
    ".next": ("Next.js build", "package.json"),
    ".nuxt": ("Nuxt build", "package.json"),
    ".angular": ("Angular cache", "angular.json"),
    ".turbo": ("Turborepo cache", None),
    ".parcel-cache": ("Parcel cache", None),
    "__pycache__": ("Python bytecode", None),
    ".pytest_cache": ("Pytest cache", None),
    ".mypy_cache": ("Mypy cache", None),
    ".tox": ("Tox environments", None),
    "obj": (".NET build", "*.csproj"),
    "bin": (".NET build", "*.csproj"),
    ".venv": ("Python environment", "pyvenv.cfg@self"),
    "venv": ("Python environment", "pyvenv.cfg@self"),
}
PURGE_RECENT_DAYS = 7
PURGE_SKIP_DIRS = {"windows", "program files", "program files (x86)", "programdata", "appdata", "$recycle.bin",
                   "system volume information", ".git", ".hg", ".svn"}


def purge_roots():
    """Where projects usually live: the user's code folders that exist (Documents included)."""
    home = os.path.expanduser("~")
    names = ("source", "Projects", "projects", "dev", "Dev", "code", "Code", "GitHub", "repos", "src",
             "Documents", "Desktop", "workspace", "Work")
    seen, out = set(), []
    for n in names:
        p = os.path.join(home, n)
        key = os.path.normcase(p)
        if key not in seen and os.path.isdir(p):
            seen.add(key)
            out.append(p)
    return out


def _purge_kind(parent, name, path):
    spec = PURGE_KINDS.get(name)
    if spec is None:
        return None
    label, need = spec
    if need is None:
        return label
    for n in (need if isinstance(need, tuple) else (need,)):
        if n.endswith("@self"):
            if os.path.isfile(os.path.join(path, n[:-5])):
                return label
        elif "*" in n:
            if glob.glob(os.path.join(glob.escape(parent), n)):
                return label
        elif os.path.exists(os.path.join(parent, n)):
            return label
    return None


def _dir_size_age(path, cancel=None, limit_s=20.0):
    """(bytes, newest change time, complete?) of everything under path."""
    total, newest, t0 = 0, 0.0, time.perf_counter()
    stack = [path]
    while stack:
        p = stack.pop()
        try:
            it = os.scandir(p)
        except OSError:
            continue
        with it:
            for e in it:
                if cancel is not None and cancel.is_set():
                    raise ScanCancelled()
                try:
                    if _is_link(e):
                        continue
                    st = e.stat(follow_symlinks=False)
                    newest = max(newest, st.st_mtime)
                    if e.is_dir(follow_symlinks=False):
                        stack.append(e.path)
                    else:
                        total += st.st_size
                except OSError:
                    continue
        if time.perf_counter() - t0 > limit_s:
            return total, newest, False
    return total, newest, True


def find_project_artifacts(roots=None, cancel=None, progress=None, max_depth=6):
    """Rebuildable leftovers in project folders (node_modules, Rust target, build output,
    caches...): [{project, path, name, kind, size, newest, complete, recent}]. A leftover is
    never looked inside for more; anything changed in the last PURGE_RECENT_DAYS days is
    marked recent (not ticked by default)."""
    roots = roots or purge_roots()
    out, seen = [], set()
    now = time.time()
    for root in roots:
        stack = [(root, 0)]
        while stack:
            path, depth = stack.pop()
            if progress is not None:
                progress(path, len(out))
            try:
                it = os.scandir(path)
            except OSError:
                continue
            with it:
                entries = list(it)
            for e in entries:
                if cancel is not None and cancel.is_set():
                    raise ScanCancelled()
                try:
                    if _is_link(e) or not e.is_dir(follow_symlinks=False):
                        continue
                except OSError:
                    continue
                key = os.path.normcase(e.path)
                if key in seen or e.name.lower() in PURGE_SKIP_DIRS:
                    continue
                kind = _purge_kind(path, e.name, e.path)
                if kind:
                    seen.add(key)
                    size, newest, complete = _dir_size_age(e.path, cancel)
                    if size <= 0:
                        continue
                    out.append({"project": path, "path": e.path, "name": e.name, "kind": kind, "size": size,
                                "newest": newest, "complete": complete,
                                "recent": not newest or now - newest < PURGE_RECENT_DAYS * 86400,
                                "keep": kind == "Python environment"})
                elif depth < max_depth and not e.name.startswith("."):
                    stack.append((e.path, depth + 1))
    out.sort(key=lambda a: (-sum(b["size"] for b in out if b["project"] == a["project"]), a["project"], -a["size"]))
    return out


def remove_tree(path):
    """Delete a folder for good (read-only files included). Raises OSError."""
    import stat as _stat

    def onexc(func, p, _exc):
        try:
            os.chmod(p, _stat.S_IWRITE)
            func(p)
        except OSError:
            raise
    if sys.version_info >= (3, 12):
        shutil.rmtree(path, onexc=onexc)
    else:
        shutil.rmtree(path, onerror=lambda f, p, e: onexc(f, p, e))


# ---- Installers: setup files lying about -----------------------------------------------------
INSTALLER_EXTS = {".msi": "Windows Installer", ".msix": "App package", ".msixbundle": "App package",
                  ".appx": "App package", ".appxbundle": "App package", ".iso": "Disc image", ".img": "Disc image"}
_SETUP_WORD_RE = re.compile(r"(setup|install|redist)", re.I)


def installer_roots():
    home = os.path.expanduser("~")
    out = []
    for name, label in (("Downloads", "Downloads"), ("Desktop", "Desktop"), ("Documents", "Documents")):
        p = os.path.join(home, name)
        if os.path.isdir(p):
            out.append((p, label))
    try:                                         # the Downloads folder may have been moved
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as k:
            dl = os.path.expandvars(winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0])
            if os.path.isdir(dl) and all(os.path.normcase(dl) != os.path.normcase(p) for p, _l in out):
                out.insert(0, (dl, "Downloads"))
    except OSError:
        pass
    return out


_UNINSTALLER_RE = re.compile(r"^unins|uninstall", re.I)


def _installer_kind(path, name):
    low = name.lower()
    if _UNINSTALLER_RE.search(low):              # a program's own uninstaller: removing it breaks uninstalling
        return None
    ext = os.path.splitext(low)[1]
    if ext in INSTALLER_EXTS:
        return INSTALLER_EXTS[ext]
    if ext == ".exe":
        return "Setup program" if _SETUP_WORD_RE.search(low) or _has_installer_marks(path) else None
    if ext == ".zip":
        try:
            with zipfile.ZipFile(path) as z:
                names = [n.lower() for n in z.namelist()[:400]]
        except (OSError, zipfile.BadZipFile, RuntimeError, ValueError):
            return None                            # unreadable or damaged: left alone
        if any(n.endswith((".msi", ".msix")) or (n.endswith(".exe") and _SETUP_WORD_RE.search(os.path.basename(n)))
               for n in names):
            return "Installer archive"
    return None


def _has_installer_marks(path):
    """Does an .exe look like an installer (Inno Setup, NSIS, InstallShield, WiX burn...)?"""
    try:
        with open(path, "rb") as fh:
            head = fh.read(1 << 20)
    except OSError:
        return False
    return any(m in head for m in (b"Inno Setup Setup Data", b"Nullsoft Install System", b"InstallShield",
                                    b"WixBundleManifest", b"Setup Factory", b"InstallAware"))


def find_installers(cancel=None, max_depth=2):
    """Setup files in Downloads, Desktop and Documents: [{path, name, kind, size, where, age_days}]."""
    out, now = [], time.time()
    for root, label in installer_roots():
        stack = [(root, 0)]
        while stack:
            path, depth = stack.pop()
            try:
                it = os.scandir(path)
            except OSError:
                continue
            with it:
                for e in it:
                    if cancel is not None and cancel.is_set():
                        raise ScanCancelled()
                    try:
                        if _is_link(e):
                            continue
                        if e.is_dir(follow_symlinks=False):
                            if depth < max_depth and not e.name.startswith("."):
                                stack.append((e.path, depth + 1))
                            continue
                        kind = _installer_kind(e.path, e.name)
                        if not kind:
                            continue
                        st = e.stat(follow_symlinks=False)
                        out.append({"path": e.path, "name": e.name, "kind": kind, "size": st.st_size, "where": label,
                                    "age_days": max(0, int((now - st.st_mtime) // 86400))})
                    except OSError:
                        continue
    out.sort(key=lambda a: -a["size"])
    return out


# ---- Maintenance: Windows' own refresh jobs --------------------------------------------------
def _run_quiet(args, timeout=120):
    r = subprocess.run(args, capture_output=True, text=True, timeout=timeout,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return r.returncode, (r.stdout or "") + (r.stderr or "")


def maint_flush_dns():
    rc, out = _run_quiet(["ipconfig", "/flushdns"])
    if rc:
        raise OSError(out.strip() or f"ipconfig failed ({rc})")
    return "DNS cache cleared"


def maint_thumbnails():
    folder = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Explorer")
    gone = kept = freed = 0
    for p in glob.glob(os.path.join(folder, "thumbcache_*.db")) + glob.glob(os.path.join(folder, "iconcache_*.db")):
        try:
            sz = os.path.getsize(p)
            os.remove(p)
            gone += 1
            freed += sz
        except OSError:
            kept += 1                               # in use by Explorer: refreshed on next sign-in
    return f"{gone} cache files removed" + (f", {kept} in use" if kept else "") + f" ({freed // (1 << 20)} MB)"


def maint_icon_cache():
    exe = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "ie4uinit.exe")
    rc, out = _run_quiet([exe, "-show"])
    if rc not in (0, 1):
        raise OSError(out.strip() or f"ie4uinit failed ({rc})")
    return "Icon cache refreshed"


def maint_restart_explorer():
    _run_quiet(["taskkill", "/f", "/im", "explorer.exe"], timeout=30)
    time.sleep(1.0)
    subprocess.Popen([os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "explorer.exe")],
                     creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return "Explorer restarted"


def maint_trim_drives():
    rc, out = _run_quiet(["powershell", "-NoProfile", "-Command",
                          "Get-Volume | Where-Object { $_.DriveType -eq 'Fixed' -and $_.DriveLetter } | "
                          "ForEach-Object { try { Optimize-Volume -DriveLetter $_.DriveLetter -ReTrim -ErrorAction Stop; "
                          "$_.DriveLetter } catch { } }"],
                         timeout=900)
    letters = [x.strip() for x in out.splitlines() if len(x.strip()) == 1]
    return (f"Optimized {plural_s(len(letters), 'drive')} ({', '.join(d + ':' for d in letters)})"
            if letters else "No SSDs to optimize")


def maint_rebuild_search():
    """Windows' own way to rebuild the search index: stop the Windows Search service, mark its
    setup as not done (it then starts a fresh index) and start it again. Nothing else is
    touched; searching is slower until the index is rebuilt in the background."""
    script = (
        "$ErrorActionPreference='Stop';"
        "$s=Get-Service WSearch -ErrorAction SilentlyContinue;"
        "if(-not $s){'NOSERVICE';exit 0};"
        "if($s.StartType -eq 'Disabled'){'DISABLED';exit 0};"
        "Stop-Service WSearch -Force;"
        "Set-ItemProperty -Path 'HKLM:\\SOFTWARE\\Microsoft\\Windows Search' -Name SetupCompletedSuccessfully "
        "-Value 0 -Type DWord;"
        "Start-Service WSearch;'OK'")
    rc, out = _run_quiet(["powershell", "-NoProfile", "-Command", script], timeout=180)
    text = out.strip()
    if "NOSERVICE" in text:
        return "Windows Search isn't installed: nothing to rebuild"
    if "DISABLED" in text:
        return "Windows Search is turned off: nothing to rebuild"
    if rc or "OK" not in text:
        raise OSError(text.splitlines()[-1] if text else f"PowerShell failed ({rc})")
    return "Search index is being rebuilt in the background (searches are slower until it's done)"


def plural_s(n, word):
    return f"{n} {word}" + ("" if n == 1 else "s")


def maint_check_system():
    rc, out = _run_quiet(["sfc", "/verifyonly"], timeout=3600)
    text = out.replace("\x00", "")
    if "did not find any integrity violations" in text:
        return "No problems found"
    if "found integrity violations" in text:
        return "Problems found: run 'sfc /scannow' as administrator to repair"
    raise OSError(text.strip().splitlines()[-1] if text.strip() else f"sfc failed ({rc})")


MAINTENANCE = (   # key, title, what it does, needs administrator, the job
    ("dns", "Refresh the DNS cache", "Clears remembered web addresses, which fixes sites that won't load after a change.",
     True, maint_flush_dns),
    ("thumbs", "Refresh thumbnails", "Removes Explorer's picture previews; Windows makes fresh ones as you browse.",
     False, maint_thumbnails),
    ("icons", "Rebuild the icon cache", "Fixes blank or wrong icons on the desktop and in Explorer.",
     False, maint_icon_cache),
    ("explorer", "Restart Explorer", "Restarts the taskbar and file windows, which clears most glitches. Open folders close.",
     False, maint_restart_explorer),
    ("search", "Rebuild the search index", "Starts Windows Search's index afresh, which fixes searches that miss files. "
     "Searching is slower for a while as it rebuilds.", True, maint_rebuild_search),
    ("trim", "Optimize drives", "Tells your SSDs which space is free (TRIM), so they stay fast.",
     True, maint_trim_drives),
    ("sfc", "Check system files", "Has Windows check its own files for damage (read-only, takes a few minutes).",
     True, maint_check_system),
)
