"""Registry cleaner: finds registry entries left behind by programs that are gone, backs them
up, removes the ones the user approves, checks each removal, and rolls back what it can if
something fails.

The scan follows these steps:
   1. Detect the Windows version and architecture.
   2. Open the registry: the 64-bit and 32-bit views, the current user, the rights we have.
   3. Load the cleaning rules (RULES: shared DLLs, file extensions, ActiveX/COM, type libraries,
      applications, fonts, app paths, help files, installer, obsolete software, startup entries,
      Start Menu ordering, MUI cache, sound events, Windows services).
   4. Build an inventory of installed software (who owns which folder).
   5. Enumerate each rule's registry locations,
   6. normalise what they hold (expand variables, parse command lines, normalise GUIDs,
      resolve paths),
   7. and run each rule's analyser.
   8. Validate every suspicious reference: the file really is missing, which program owned it,
      what depends on it, its architecture, whether Windows protects it, and whether Windows
      has a working alternative.
   9. Classify each finding,
  10. give it a confidence and a risk,
  11. and write a scan report.
Fixing (fix()) then does the rest:
  12. only what the user ticked (their approval),
  13. a transaction backup of every key it touches,
  14. each entry checked again,
  15. the changes made,
  16. each change verified,
  17. every result recorded,
  18. on a failure: the rest of that group stopped, the group's finished changes rolled back,
      and an incomplete recovery reported,
  19. and a final report.

It is deliberately cautious. Only entries whose target is certainly missing are offered: a file
or folder on a local fixed drive that Windows reports as "not found". Never judged, so never
offered: paths in the Windows folder or WindowsApps, network, removable or absent drives, paths
we can't read, relative paths and unexpanded %variables%, Windows' own file types, Windows
Installer products, system components, drivers and the per-user default app choice.
"""

import ctypes
import os
import platform
import re
import subprocess
import sys
import time
import winreg
from ctypes import wintypes

HKCU, HKLM = winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE
HIVE_NAME = {HKCU: "HKEY_CURRENT_USER", HKLM: "HKEY_LOCAL_MACHINE"}
VIEW = winreg.KEY_WOW64_64KEY          # always the 64-bit view; 32-bit keys are read by their WOW6432Node path
CLASSES = r"Software\Classes"
CV = r"Microsoft\Windows\CurrentVersion"
DELETE = 0x00010000

# Step 3: the cleaning rules: (key, title, risk, what it finds)
RULES = (
    ("ext", "File extensions", "low", "file types, Open with entries and links that point to programs that are gone"),
    ("shared", "Shared DLLs", "low", "shared file counters for files that are gone"),
    ("com", "ActiveX / COM", "medium", "components whose program file is gone"),
    ("typelib", "Type libraries", "medium", "type libraries whose file is gone"),
    ("apps", "Applications", "low", "programs listed for Open with that are gone"),
    ("fonts", "Fonts", "low", "fonts whose file is gone"),
    ("apppaths", "Application paths", "low", "Run-box shortcuts to programs that are gone"),
    ("help", "Help files", "low", "help files that are gone"),
    ("installer", "Installer", "low", "folders Windows Installer tracks that are gone"),
    ("obsolete", "Obsolete software", "medium", "programs listed as installed whose files are gone"),
    ("startup", "Startup entries", "low", "programs set to start with Windows that are gone"),
    ("menuorder", "Start Menu ordering", "low", "the old Start menu's saved order, which Windows rebuilds"),
    ("mui", "MUI cache", "low", "remembered names of programs that are gone"),
    ("sounds", "Sound events", "low", "sounds set to play files that are gone"),
    ("services", "Windows services", "high", "services whose program file is gone"),
)
RULE_TITLE = {k: t for k, t, _r, _d in RULES}
RULE_RISK = {k: r for k, _t, r, _d in RULES}
CATEGORIES = tuple((k, t, d) for k, t, _r, d in RULES)       # (kept for older callers)

# Top-level class keys that are never program file types
CLASS_SKIP = {"*", "clsid", "interface", "typelib", "appid", "applications", "installer", "local settings",
              "wow6432node", "directory", "drive", "folder", "allfilesystemobjects", "systemfileassociations",
              "unknown", "desktopbackground", "librarylocation", "libraryfolder", "network", "printers",
              "mime", "protocols", "media type", "kindmap", "propertysystem", "extensions", "mscfile",
              "exefile", "batfile", "cmdfile", "comfile", "lnkfile", "piffile", "regfile", "inffile",
              "dllfile", "sysfile", "ocxfile", "cplfile", "scrfile", "msi.package", "msi.patch",
              "msiexec", "internet.url", "http", "https", "ftp", "mailto", "file", "shell"}
# File types Windows itself owns: left alone even when broken (a Windows update or feature may bring them back)
WINDOWS_TYPE = re.compile(r"^(?:[a-z]+file|appx.*|windows\..*|microsoft\..*|msedge.*|ie\..*|wmp.*|paint\..*|shell\..*|"
                          r"photoviewer\..*|wordpad\..*|mspaint.*|notepad.*|wmplayer\..*|zune\..*|"
                          r"xbox.*|ms-.*|search.*|cabfolder|compressedfolder|camerafile|conferencelink|"
                          r"audiocd|dvd|msinfofile|htmlfile|mhtmlfile|xmlfile|giffile|jpegfile|pngfile|textfile)$", re.I)
HOST_EXES = {"cmd.exe", "powershell.exe", "pwsh.exe", "wscript.exe", "cscript.exe", "mshta.exe",
             "msiexec.exe", "explorer.exe", "conhost.exe", "rundll32.exe", "regsvr32.exe", "dllhost.exe",
             "svchost.exe"}
GUID_RE = re.compile(r"^\{?([0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12})\}?$")

_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
_k32.GetFileAttributesW.argtypes = [wintypes.LPCWSTR]
_k32.GetFileAttributesW.restype = wintypes.DWORD
_k32.GetDriveTypeW.argtypes = [wintypes.LPCWSTR]
_k32.GetDriveTypeW.restype = wintypes.UINT
_adv = ctypes.WinDLL("advapi32")
_adv.RegDeleteTreeW.argtypes = [wintypes.HKEY, wintypes.LPCWSTR]
_adv.RegDeleteTreeW.restype = wintypes.LONG
INVALID_ATTRS, DRIVE_FIXED = 0xFFFFFFFF, 3
NOT_FOUND = (2, 3)                      # ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND


class Cancelled(Exception):
    pass


def windows_type(progid):
    return bool(WINDOWS_TYPE.match(progid or ""))


# ---- steps 1-2: the system and the registry ------------------------------------------------------
def environment():
    """Windows version and architecture, the registry views, the user and our rights."""
    v = sys.getwindowsversion()
    nt = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    name = _value(HKLM, nt, "ProductName") or "Windows"
    build = int(_value(HKLM, nt, "CurrentBuildNumber") or v.build)
    if build >= 22000 and isinstance(name, str):
        name = name.replace("Windows 10", "Windows 11")      # (Windows 11 still calls itself 10 here)
    disp = _value(HKLM, nt, "DisplayVersion") or ""
    arch = (os.environ.get("PROCESSOR_ARCHITEW6432") or os.environ.get("PROCESSOR_ARCHITECTURE") or
            platform.machine()).upper()
    os64 = arch in ("AMD64", "ARM64", "IA64")
    try:
        admin = bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        admin = False
    return {"windows": f"{name} {disp}".strip(), "build": build, "arch": arch, "os64": os64,
            "view64": os64, "view32": os64 and _exists(HKLM, r"SOFTWARE\WOW6432Node"),
            "user": os.environ.get("USERNAME", "?"), "domain": os.environ.get("USERDOMAIN", ""),
            "admin": admin, "python64": sys.maxsize > 2 ** 32}


# ---- step 6: normalising paths, commands and GUIDs -------------------------------------------------
def _norm(p):
    return os.path.normcase(os.path.normpath(p))


def norm_guid(s):
    m = GUID_RE.match((s or "").strip())
    return "{" + m.group(1).upper() + "}" if m else None


def _windir():
    return os.environ.get("SystemRoot") or os.environ.get("windir") or r"C:\Windows"


def _never_judged_roots():
    env = os.environ
    roots = [_windir(), os.path.join(env.get("ProgramFiles", r"C:\Program Files"), "WindowsApps"),
             os.path.join(env.get("ProgramData", r"C:\ProgramData"), "Microsoft", "Windows Defender")]
    return [_norm(r) for r in roots if r]


_ROOTS = None
_drive_cache = {}


def _under(p, root):
    return p == root or p.startswith(root.rstrip("\\") + "\\")


def resolve_path(raw):
    """A registry path made absolute: variables expanded, quotes and NT prefixes removed."""
    p = os.path.expandvars(str(raw or "").strip().strip('"').strip())
    for pre in ("\\??\\", "\\\\?\\"):
        if p.startswith(pre):
            p = p[len(pre):]
    if p.lower().startswith("\\systemroot\\"):
        p = _windir() + p[11:]
    return p


def path_state(raw, flavours=True, windows_ok=False):
    """'ok', 'missing' or 'unknown' for a file or folder path from the registry. 'missing' only
    when Windows says the path or its folder is not there on a present, local fixed drive.
    windows_ok: judge paths in the Windows folder too (fonts)."""
    global _ROOTS
    if raw is None:
        return "unknown"
    p = resolve_path(raw)
    if not p or "%" in p or not re.match(r"^[A-Za-z]:\\", p) or any(c in p for c in '*?<>|"'):
        return "unknown"
    p = p.rstrip("\\") if len(p) > 3 else p
    n = _norm(p)
    if _ROOTS is None:
        _ROOTS = _never_judged_roots()
    if not windows_ok and any(_under(n, r) for r in _ROOTS):
        return "unknown"
    drive = n[:3]
    t = _drive_cache.get(drive)
    if t is None:
        t = _drive_cache[drive] = _k32.GetDriveTypeW(drive)
    if t != DRIVE_FIXED:
        return "unknown"
    ctypes.set_last_error(0)
    if _k32.GetFileAttributesW(p) != INVALID_ATTRS:
        return "ok"
    if ctypes.get_last_error() not in NOT_FOUND:
        return "unknown"                     # access denied, in use, ...: not ours to judge
    if flavours:                             # architecture: %ProgramFiles% means (x86) for 32-bit programs
        pf, pf86 = "\\program files\\", "\\program files (x86)\\"
        alt = n.replace(pf, pf86, 1) if pf in n else n.replace(pf86, pf, 1) if pf86 in n else None
        if alt and path_state(alt, flavours=False) != "missing":
            return "unknown"
    return "missing"


_EXT = r"\.(?:exe|com|bat|cmd|dll|cpl|scr|msc|vbs|vbe|js|jse|wsf|ps1|jar|py|pyw|ico|ocx|sys|tlb|olb)"
_UNQUOTED = re.compile(r"^(.+?" + _EXT + r")(?=$|[\s,])", re.I)


def command_target(cmd):
    """The file a command line runs (expanded), or None when that can't be told for sure:
    "%1" commands, bare names found through PATH, script hosts and so on."""
    if not cmd:
        return None
    s = resolve_path(cmd) if str(cmd).strip().startswith(("\\??\\", "\\SystemRoot")) else \
        os.path.expandvars(str(cmd).strip())
    if s.startswith('"'):
        end = s.find('"', 1)
        if end < 0:
            return None
        exe, rest = s[1:end], s[end + 1:]
    else:
        m = _UNQUOTED.match(s)
        if not m:
            return None
        exe, rest = m.group(1), s[m.end():]
    exe = exe.strip()
    if "%" in exe or "\\" not in exe:
        return None
    base = os.path.basename(exe).lower()
    if base == "rundll32.exe":               # the DLL it loads is the real target
        rest = rest.strip()
        if rest.startswith('"'):
            end = rest.find('"', 1)
            dll = rest[1:end] if end > 0 else ""
        else:
            dll = re.split(r"[,\s]", rest, maxsplit=1)[0] if rest else ""
        return dll if dll and "\\" in dll and "%" not in dll else None
    if base in HOST_EXES:
        return None
    return exe


# ---- registry reading ---------------------------------------------------------------------------
def _open(hive, path, access=winreg.KEY_READ):
    try:
        return winreg.OpenKey(hive, path, 0, access | VIEW)
    except OSError:
        return None


def _exists(hive, path):
    k = _open(hive, path)
    if k is None:
        return False
    winreg.CloseKey(k)
    return True


def _value(hive, path, name=""):
    k = _open(hive, path)
    if k is None:
        return None
    try:
        v, t = winreg.QueryValueEx(k, name)
        return v if t in (winreg.REG_SZ, winreg.REG_EXPAND_SZ) else (v if isinstance(v, int) else None)
    except OSError:
        return None
    finally:
        winreg.CloseKey(k)


def _value_exists(hive, path, name):
    k = _open(hive, path)
    if k is None:
        return False
    try:
        winreg.QueryValueEx(k, name)
        return True
    except OSError:
        return False
    finally:
        winreg.CloseKey(k)


def _subkeys(hive, path):
    k = _open(hive, path)
    if k is None:
        return []
    out, i = [], 0
    try:
        while True:
            try:
                out.append(winreg.EnumKey(k, i))
            except OSError:
                break
            i += 1
    finally:
        winreg.CloseKey(k)
    return out


def _values(hive, path):
    """[(name, data, type)]."""
    k = _open(hive, path)
    if k is None:
        return []
    out, i = [], 0
    try:
        while True:
            try:
                out.append(winreg.EnumValue(k, i))
            except OSError:
                break
            i += 1
    finally:
        winreg.CloseKey(k)
    return out


def _counts(hive, path):
    k = _open(hive, path)
    if k is None:
        return None
    try:
        n_sub, n_val, _t = winreg.QueryInfoKey(k)
        return n_sub, n_val
    finally:
        winreg.CloseKey(k)


def full_path(hive, path):
    return HIVE_NAME[hive] + "\\" + path


def access_state(hive, path, whole_key):
    """Windows protection: 'ok' if we may change the entry, 'denied' if not."""
    try:
        k = winreg.OpenKey(hive, path, 0, winreg.KEY_SET_VALUE | (DELETE if whole_key else 0) | VIEW)
    except PermissionError:
        return "denied"
    except OSError:
        return "ok"                           # gone already: nothing to protect
    winreg.CloseKey(k)
    return "ok"


# ---- step 4: the software inventory ------------------------------------------------------------
class Inventory:
    """Installed programs (from the uninstall lists) and the folders they live in, so a missing
    file can be traced to the program that owned it."""

    def __init__(self):
        self.programs = []                      # (name, folder normalised or None)
        for hive, base in ((HKLM, f"SOFTWARE\\{CV}\\Uninstall"), (HKLM, f"SOFTWARE\\WOW6432Node\\{CV}\\Uninstall"),
                           (HKCU, f"Software\\{CV}\\Uninstall")):
            for name in _subkeys(hive, base):
                p = f"{base}\\{name}"
                disp = _value(hive, p, "DisplayName")
                if not isinstance(disp, str) or not disp.strip():
                    continue
                loc = _value(hive, p, "InstallLocation")
                folder = None
                if isinstance(loc, str) and loc.strip() and path_state(loc) == "ok":
                    folder = _norm(resolve_path(loc)).rstrip("\\")
                    if len(folder) <= 3:
                        folder = None
                self.programs.append((disp.strip(), folder))

    def __len__(self):
        return len(self.programs)

    def owner(self, path):
        """The installed program whose folder holds path, or None."""
        if not path:
            return None
        n = _norm(resolve_path(path))
        best = None
        for name, folder in self.programs:
            if folder and _under(n, folder) and (best is None or len(folder) > len(best[1])):
                best = (name, folder)
        return best[0] if best else None


# ---- file types as Windows sees them ---------------------------------------------------------------
class Classes:
    """HKEY_CLASSES_ROOT (the user's own over the machine's), each ProgID's state cached."""

    def __init__(self):
        self._state = {}

    @staticmethod
    def exists(progid):
        k = None
        try:
            k = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid, 0, winreg.KEY_READ)
            return True
        except OSError:
            return False
        finally:
            if k is not None:
                winreg.CloseKey(k)

    def state(self, progid):
        """(state, target): 'missing' (no such file type), 'broken' (every verb runs a file
        that is gone; target: that file), 'ok' or 'unknown'."""
        key = progid.lower()
        if key not in self._state:
            self._state[key] = self._judge(progid, 0)
        return self._state[key]

    def _judge(self, progid, depth):
        if not progid or depth > 3:
            return "unknown", None
        if not self.exists(progid):
            return "missing", None
        cur = _value(winreg.HKEY_CLASSES_ROOT, progid + r"\CurVer")
        if isinstance(cur, str) and cur and cur.lower() != progid.lower():
            st, tgt = self._judge(cur, depth + 1)
            if st != "missing":
                return st, tgt
        if _exists(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
            return "ok", None                     # a COM-backed type: not ours to judge
        return verbs_state(lambda sub: _subkeys(winreg.HKEY_CLASSES_ROOT, progid + "\\" + sub),
                           lambda sub, name="": _value(winreg.HKEY_CLASSES_ROOT, progid + "\\" + sub, name))

    def friendly(self, progid):
        """A short name for a file type, for "Windows will use ... instead"."""
        cmd = None
        for verb in ("open", "edit", "play"):
            cmd = _value(winreg.HKEY_CLASSES_ROOT, progid + rf"\shell\{verb}\command")
            if cmd:
                break
        exe = command_target(cmd) if cmd else None
        if exe:
            return os.path.splitext(os.path.basename(exe))[0]
        name = _value(winreg.HKEY_CLASSES_ROOT, progid)
        if isinstance(name, str) and name and not name.startswith("@"):
            return name
        return progid


def verbs_state(subkeys, value):
    """Judge a class's shell verbs: 'ok' if any verb works or can't be judged, 'broken' if every
    verb with a command runs a missing file, 'unknown' if it has no verbs at all."""
    verbs = subkeys("shell")
    if not verbs:
        return "unknown", None
    missing = None
    for verb in verbs:
        sub = f"shell\\{verb}\\command"
        if value(sub, "DelegateExecute") is not None:
            return "ok", None
        cmd = value(sub)
        if not cmd:
            continue
        tgt = command_target(cmd)
        st = path_state(tgt) if tgt else "unknown"
        if st != "missing":
            return "ok", None
        missing = missing or tgt
    return ("broken", missing) if missing else ("unknown", None)


# ---- findings --------------------------------------------------------------------------------
def _issue(cat, hive, path, value, title, why, target=None, recheck=None, alt="", kind="Missing file",
           group=None, risk=None, service=None):
    """value None: remove the whole key; a string ("" = the key's default value): remove that value.
    kind: the classification (step 9). group: issues that depend on each other (step 18)."""
    return {"cat": cat, "hive": hive, "path": path, "value": value, "title": title, "why": why,
            "target": target, "alt": alt, "recheck": recheck, "kind": kind,
            "group": (group or (target and _norm(resolve_path(target))) or path).lower(),
            "risk": risk or RULE_RISK.get(cat, "medium"), "confidence": "high", "owner": None,
            "service": service, "id": f"{full_path(hive, path)}|{'' if value is None else '=' + value}".lower(),
            "machine": hive == HKLM, "tick": True}


def _missing(t):
    return lambda: path_state(t) == "missing"


# ---- step 7: the analysers, one per rule --------------------------------------------------------
def rule_ext(ctx, out, cancel):
    """File extensions: each extension's default ProgID resolved, its verbs' commands checked,
    a working alternative looked for; Open with suggestions; program file types and links."""
    cls = ctx["classes"]
    for hive in (HKCU, HKLM):
        for name in _subkeys(hive, CLASSES):
            cancel()
            if not name.startswith(".") or len(name) < 2:
                continue
            ext_path = f"{CLASSES}\\{name}"
            prog = _value(hive, ext_path)
            if hive == HKCU and _counts(hive, ext_path) == (0, 0):
                out.append(_issue("ext", hive, ext_path, None, f"{name} files", "An empty file type entry",
                                  kind="Orphaned entry", recheck=lambda h=hive, p=ext_path: _counts(h, p) == (0, 0)))
                continue
            if isinstance(prog, str) and prog.strip() and not windows_type(prog.strip()):
                prog = prog.strip()
                st, tgt = cls.state(prog)
                if st in ("missing", "broken"):
                    alt = _alternative(cls, hive, name, prog)
                    why = (f"Points to the file type \u201c{prog}\u201d, which no longer exists" if st == "missing"
                           else f"Opens with {tgt}, which is no longer there")
                    out.append(_issue("ext", hive, ext_path, "", f"{name} files", why, target=tgt, alt=alt,
                                      kind="Missing file type" if st == "missing" else "Missing program",
                                      group="progid:" + prog.lower(),
                                      recheck=lambda p=prog: Classes().state(p)[0] in ("missing", "broken")))
            _openwith_values(cls, hive, ext_path + r"\OpenWithProgids", name, out)
    fe = rf"Software\{CV}\Explorer\FileExts"
    for name in _subkeys(HKCU, fe):
        cancel()
        if name.startswith("."):
            _openwith_values(cls, HKCU, f"{fe}\\{name}\\OpenWithProgids", name, out)
    for hive in (HKCU, HKLM):                               # program file types and link handlers
        for name in _subkeys(hive, CLASSES):
            cancel()
            low = name.lower()
            if name.startswith(".") or low in CLASS_SKIP or windows_type(name):
                continue
            path = f"{CLASSES}\\{name}"
            if not _exists(hive, path + r"\shell") or _exists(hive, path + r"\CLSID"):
                continue
            st, tgt = verbs_state(lambda sub, h=hive, p=path: _subkeys(h, p + "\\" + sub),
                                  lambda sub, n="", h=hive, p=path: _value(h, p + "\\" + sub, n))
            if st != "broken":
                continue
            link = _value(hive, path, "URL Protocol") is not None
            label = _value(hive, path)
            title = name + (f" \u00b7 {label}" if isinstance(label, str) and label and not label.startswith("@")
                            and label.lower() != low else "")
            out.append(_issue("ext", hive, path, None, title,
                              ("Link handler" if link else "File type") + f" for {tgt}, which is no longer there",
                              target=tgt, kind="Missing program", group="progid:" + low, recheck=_missing(tgt)))


def _openwith_values(cls, hive, path, ext, out):
    for vname, _data, _t in _values(hive, path):
        if not vname or windows_type(vname):      # Windows' own (and other users' Store apps)
            continue
        st, tgt = cls.state(vname)
        if st not in ("missing", "broken"):
            continue
        why = (f"Suggests \u201c{vname}\u201d, which no longer exists" if st == "missing"
               else f"Suggests {os.path.basename(tgt or '') or vname}, which is no longer there")
        out.append(_issue("ext", hive, path, vname, f"{ext} \u00b7 {vname}", why, target=tgt,
                          kind="Missing file type" if st == "missing" else "Missing program",
                          group="progid:" + vname.lower(),
                          recheck=lambda p=vname: Classes().state(p)[0] in ("missing", "broken")))


def _alternative(cls, hive, ext, broken):
    """What Windows will open the files with once the broken link is gone."""
    cands = []
    if hive == HKCU:
        cands.append(_value(HKLM, f"{CLASSES}\\{ext}"))
    cands.append(_value(HKCU, rf"Software\{CV}\Explorer\FileExts\{ext}\UserChoice", "ProgId"))
    for h in (HKCU, HKLM):
        cands += [n for n, _d, _t in _values(h, f"{CLASSES}\\{ext}\\OpenWithProgids")]
    seen = set()
    for c in cands:
        if not isinstance(c, str) or not c.strip() or c.lower() == broken.lower() or c.lower() in seen:
            continue
        seen.add(c.lower())
        if cls.state(c)[0] == "ok":
            return cls.friendly(c)
    return ""


def rule_shared(ctx, out, cancel):
    for base in (rf"SOFTWARE\{CV}\SharedDLLs", rf"SOFTWARE\WOW6432Node\{CV}\SharedDLLs"):
        for name, _d, _t in _values(HKLM, base):
            cancel()
            if path_state(name) == "missing":
                out.append(_issue("shared", HKLM, base, name, os.path.basename(name) or name,
                                  f"{name} is no longer there", target=name, recheck=_missing(name)))


def _com_server_states(hive, clsid_path):
    """The states of a class's servers (InprocServer32, LocalServer32 ...), or None if it has
    something we don't judge (no servers, .NET classes, TreatAs, AppID-hosted)."""
    subs = {s.lower() for s in _subkeys(hive, clsid_path)}
    if "treatas" in subs or _value(hive, clsid_path, "AppID") is not None:
        return None
    states = []
    for srv in ("InprocServer32", "LocalServer32", "InprocHandler32"):
        if srv.lower() not in subs:
            continue
        p = f"{clsid_path}\\{srv}"
        if _value(hive, p, "Assembly") is not None or _value(hive, p, "Class") is not None:
            return None                               # a .NET class: runs from mscoree
        raw = _value(hive, p)
        if not isinstance(raw, str) or not raw.strip():
            continue
        tgt = command_target(raw) if srv == "LocalServer32" else resolve_path(raw)
        states.append((path_state(tgt) if tgt else "unknown", tgt))
    return states or None


def rule_com(ctx, out, cancel):
    """ActiveX / COM classes whose every server file is gone (and that have no working
    registration in the other view)."""
    views = [(HKCU, rf"{CLASSES}\CLSID", None), (HKLM, rf"{CLASSES}\CLSID", rf"{CLASSES}\WOW6432Node\CLSID")]
    if ctx["env"]["view32"]:
        views.append((HKLM, rf"{CLASSES}\WOW6432Node\CLSID", rf"{CLASSES}\CLSID"))
    for hive, base, other in views:
        for name in _subkeys(hive, base):
            cancel()
            guid = norm_guid(name)
            if not guid:
                continue
            path = f"{base}\\{name}"
            states = _com_server_states(hive, path)
            if not states or any(s != "missing" for s, _t in states):
                continue
            if other and _exists(hive, f"{other}\\{name}"):          # an alternative registration
                alt = _com_server_states(hive, f"{other}\\{name}")
                if alt and any(s != "missing" for s, _t in alt):
                    continue
            tgt = states[0][1]
            label = _value(hive, path)
            title = label if isinstance(label, str) and label.strip() and not label.startswith("@") else guid
            out.append(_issue("com", hive, path, None, title,
                              f"{guid} runs {tgt}, which is no longer there"
                              + (" (32-bit)" if "wow6432node" in base.lower() else ""),
                              target=tgt, recheck=_missing(tgt)))


def rule_typelib(ctx, out, cancel):
    for hive in (HKCU, HKLM):
        base = rf"{CLASSES}\TypeLib"
        for name in _subkeys(hive, base):
            cancel()
            guid = norm_guid(name)
            if not guid:
                continue
            for ver in _subkeys(hive, f"{base}\\{name}"):
                vpath = f"{base}\\{name}\\{ver}"
                files = []
                for lcid in _subkeys(hive, vpath):
                    if not re.fullmatch(r"[0-9a-fA-F]+", lcid):
                        continue
                    for plat in _subkeys(hive, f"{vpath}\\{lcid}"):
                        raw = _value(hive, f"{vpath}\\{lcid}\\{plat}")
                        if isinstance(raw, str) and raw.strip():
                            f = re.sub(r"(\.\w+)\\\d+$", r"\1", resolve_path(raw))   # "file.exe\3": resource 3 in it
                            files.append(f)
                if not files:
                    continue
                if all(path_state(f) == "missing" for f in files):
                    label = _value(hive, vpath)
                    title = (label if isinstance(label, str) and label.strip() else guid) + f" {ver}"
                    out.append(_issue("typelib", hive, vpath, None, title,
                                      f"{os.path.basename(files[0])} is no longer there", target=files[0],
                                      recheck=lambda fs=tuple(files): all(path_state(f) == "missing" for f in fs)))


def rule_apps(ctx, out, cancel):
    for hive in (HKCU, HKLM):
        base = f"{CLASSES}\\Applications"
        for name in _subkeys(hive, base):
            cancel()
            path = f"{base}\\{name}"
            st, tgt = verbs_state(lambda sub, h=hive, p=path: _subkeys(h, p + "\\" + sub),
                                  lambda sub, n="", h=hive, p=path: _value(h, p + "\\" + sub, n))
            if st == "broken":
                out.append(_issue("apps", hive, path, None, name, f"Opens {tgt}, which is no longer there",
                                  target=tgt, kind="Missing program", recheck=_missing(tgt)))


def rule_fonts(ctx, out, cancel):
    fonts_dir = os.path.join(_windir(), "Fonts")
    user_fonts = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")
    base = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"
    for hive in (HKLM, HKCU):
        for name, data, _t in _values(hive, base):
            cancel()
            if not isinstance(data, str) or not data.strip():
                continue
            f = resolve_path(data)
            if "\\" not in f:                       # a bare name: in the Fonts folder
                cands = [os.path.join(fonts_dir, f), os.path.join(user_fonts, f)]
            else:
                cands = [f]
            if all(path_state(c, windows_ok=True) == "missing" for c in cands):
                out.append(_issue("fonts", hive, base, name, name, f"{os.path.basename(f)} is no longer there",
                                  target=cands[0],
                                  recheck=lambda cs=tuple(cands): all(path_state(c, windows_ok=True) == "missing"
                                                                      for c in cs)))


def rule_apppaths(ctx, out, cancel):
    rel = rf"{CV}\App Paths"
    for hive, base in ((HKLM, "SOFTWARE\\" + rel), (HKLM, "SOFTWARE\\WOW6432Node\\" + rel), (HKCU, "Software\\" + rel)):
        for name in _subkeys(hive, base):
            cancel()
            path = f"{base}\\{name}"
            tgt = _value(hive, path)
            if not isinstance(tgt, str) or not tgt.strip():
                continue
            exe = command_target(tgt) or resolve_path(tgt)
            if path_state(exe) == "missing":
                out.append(_issue("apppaths", hive, path, None, name, f"Points to {exe}, which is no longer there",
                                  target=exe, kind="Missing program", recheck=_missing(exe)))


def rule_help(ctx, out, cancel):
    for base in (r"SOFTWARE\Microsoft\Windows\Help", r"SOFTWARE\Microsoft\Windows\HTML Help",
                 r"SOFTWARE\WOW6432Node\Microsoft\Windows\Help", r"SOFTWARE\WOW6432Node\Microsoft\Windows\HTML Help"):
        for name, data, _t in _values(HKLM, base):
            cancel()
            if not name or not isinstance(data, str) or not data.strip():
                continue
            f = os.path.join(resolve_path(data), name)
            if path_state(f) == "missing":
                out.append(_issue("help", HKLM, base, name, name, f"{f} is no longer there", target=f,
                                  recheck=_missing(f)))


def rule_installer(ctx, out, cancel):
    base = rf"SOFTWARE\{CV}\Installer\Folders"
    for name, _d, _t in _values(HKLM, base):
        cancel()
        if path_state(name) == "missing":
            short = name.rstrip("\\")
            out.append(_issue("installer", HKLM, base, name, os.path.basename(short) or short,
                              f"{short} is no longer there", target=name, kind="Missing folder",
                              recheck=_missing(name)))


def rule_obsolete(ctx, out, cancel):
    """Programs still listed as installed whose uninstaller and folder are both gone. Windows
    Installer products, system components and updates are left to Windows."""
    for hive, base in ((HKLM, f"SOFTWARE\\{CV}\\Uninstall"), (HKLM, f"SOFTWARE\\WOW6432Node\\{CV}\\Uninstall"),
                       (HKCU, f"Software\\{CV}\\Uninstall")):
        for name in _subkeys(hive, base):
            cancel()
            path = f"{base}\\{name}"
            vals = {n.lower(): d for n, d, _t in _values(hive, path)}
            disp, us = vals.get("displayname"), vals.get("uninstallstring")
            if not isinstance(disp, str) or not disp.strip() or not isinstance(us, str) or not us.strip():
                continue
            if vals.get("systemcomponent") == 1 or vals.get("windowsinstaller") == 1 or vals.get("parentkeyname") \
                    or vals.get("releasetype") or "msiexec" in us.lower() or norm_guid(name):
                continue
            exe = command_target(us)
            if not exe or path_state(exe) != "missing":
                continue
            loc = vals.get("installlocation")
            if isinstance(loc, str) and loc.strip() and path_state(loc) != "missing":
                continue
            out.append(_issue("obsolete", hive, path, None, disp.strip(),
                              f"Its uninstaller ({os.path.basename(exe)}) and folder are gone", target=exe,
                              kind="Orphaned entry", recheck=_missing(exe)))


def rule_startup(ctx, out, cancel):
    for hive, base in ((HKCU, rf"Software\{CV}\Run"), (HKCU, rf"Software\{CV}\RunOnce"),
                       (HKLM, rf"SOFTWARE\{CV}\Run"), (HKLM, rf"SOFTWARE\{CV}\RunOnce"),
                       (HKLM, rf"SOFTWARE\WOW6432Node\{CV}\Run"), (HKLM, rf"SOFTWARE\WOW6432Node\{CV}\RunOnce")):
        for name, data, _t in _values(hive, base):
            cancel()
            if not name or not isinstance(data, str):
                continue
            exe = command_target(data)
            if exe and path_state(exe) == "missing":
                out.append(_issue("startup", hive, base, name, name, f"Starts {exe}, which is no longer there",
                                  target=exe, kind="Missing program", recheck=_missing(exe)))


def rule_menuorder(ctx, out, cancel):
    path = rf"Software\{CV}\Explorer\MenuOrder"
    cancel()
    if _exists(HKCU, path):
        out.append(_issue("menuorder", HKCU, path, None, "Start Menu order",
                          "The old Start menu's saved order; Windows rebuilds it if needed", kind="Obsolete cache",
                          recheck=lambda: _exists(HKCU, path)))


def rule_mui(ctx, out, cancel):
    base = r"Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache"
    for name, data, _t in _values(HKCU, base):
        cancel()
        if not name or name.startswith("@"):
            continue
        m = re.match(r"^(.+?\.exe)\.(FriendlyAppName|ApplicationCompany)$", name, re.I)
        if not m:
            continue
        exe = m.group(1)
        if path_state(exe) == "missing":
            friendly = m.group(2).lower() == "friendlyappname"
            shown = data if friendly and isinstance(data, str) and data else os.path.basename(exe)
            out.append(_issue("mui", HKCU, base, name, shown + ("" if friendly else " (company)"),
                              f"{exe} is no longer there", target=exe, kind="Obsolete cache", recheck=_missing(exe)))


def rule_sounds(ctx, out, cancel):
    base = r"AppEvents\Schemes\Apps"
    for app in _subkeys(HKCU, base):
        for ev in _subkeys(HKCU, f"{base}\\{app}"):
            cancel()
            for scheme in _subkeys(HKCU, f"{base}\\{app}\\{ev}"):
                path = f"{base}\\{app}\\{ev}\\{scheme}"
                wav = _value(HKCU, path)
                if isinstance(wav, str) and wav.strip() and path_state(wav) == "missing":
                    out.append(_issue("sounds", HKCU, path, "", f"{ev} ({app})",
                                      f"Plays {resolve_path(wav)}, which is no longer there", target=resolve_path(wav),
                                      recheck=_missing(wav)))


def rule_services(ctx, out, cancel):
    """Program services (not drivers) whose program file is gone. Removed with the Service
    Control Manager (sc delete), never by deleting their key."""
    base = r"SYSTEM\CurrentControlSet\Services"
    for name in _subkeys(HKLM, base):
        cancel()
        path = f"{base}\\{name}"
        typ = _value(HKLM, path, "Type")
        start = _value(HKLM, path, "Start")
        img = _value(HKLM, path, "ImagePath")
        if not isinstance(typ, int) or not (typ & 0x30) or (typ & 0x0F) or not isinstance(img, str):
            continue                                  # drivers and odd entries: never
        if start in (0, 1):
            continue                                  # boot and system start: never
        exe = command_target(img)
        if exe and path_state(exe) == "missing":
            disp = _value(HKLM, path, "DisplayName")
            title = disp if isinstance(disp, str) and disp and not disp.startswith("@") else name
            out.append(_issue("services", HKLM, path, None, title, f"Runs {exe}, which is no longer there",
                              target=exe, kind="Missing program", service=name, recheck=_missing(exe)))


ANALYSERS = {"ext": rule_ext, "shared": rule_shared, "com": rule_com, "typelib": rule_typelib, "apps": rule_apps,
             "fonts": rule_fonts, "apppaths": rule_apppaths, "help": rule_help, "installer": rule_installer,
             "obsolete": rule_obsolete, "startup": rule_startup, "menuorder": rule_menuorder, "mui": rule_mui,
             "sounds": rule_sounds, "services": rule_services}
STEPS = tuple((k, t, ANALYSERS[k]) for k, t, _r, _d in RULES)


# ---- steps 8-10: validate, classify, rate ------------------------------------------------------------
def _validate(issues, ctx):
    """Owner, protection and rating for each finding; drops the ones Windows protects."""
    inv, admin = ctx["inventory"], ctx["env"]["admin"]
    keep = []
    for i in issues:
        i["owner"] = inv.owner(i["target"]) if i["target"] else None
        if i["owner"]:                                    # its program is still installed: maybe moved or updating
            i["confidence"] = "medium"
        if i["service"] is not None:
            if not admin:
                i["locked"] = True                        # only an administrator may remove a service
        else:
            acc = access_state(i["hive"], i["path"], i["value"] is None)
            if acc == "denied":
                if i["machine"] and not admin:
                    i["locked"] = True                    # needs administrator rights
                else:
                    continue                              # protected by Windows: never offered
        i["tick"] = i["risk"] == "low" and i["confidence"] == "high" and not i.get("locked")
        keep.append(i)
    deps = {}                                             # how many entries share a dependency group
    for i in keep:
        deps[i["group"]] = deps.get(i["group"], 0) + 1
    for i in keep:
        i["deps"] = deps[i["group"]] - 1
    return keep


# ---- the scan ------------------------------------------------------------------------------------
def scan(cancel=lambda: False, on_step=None, ignore=(), rules=None, log=lambda s: None):
    """Steps 1-11. Returns (issues, report text). on_step(key, issues found by that rule)."""
    global _ROOTS
    _ROOTS = None
    _drive_cache.clear()

    def check():
        if cancel():
            raise Cancelled()
    t0 = time.time()
    env = environment()
    log(f"{env['windows']} (build {env['build']}), {env['arch']}")
    log("Registry views: 64-bit" + (" and 32-bit" if env["view32"] else "") +
        f" \u00b7 user {env['user']} \u00b7 " + ("administrator" if env["admin"] else "standard rights"))
    chosen = [r for r in RULES if rules is None or r[0] in rules]
    log(f"Loaded {len(chosen)} cleaning rules")
    inv = Inventory()
    log(f"Software inventory: {len(inv)} installed programs")
    ctx = {"env": env, "inventory": inv, "classes": Classes()}
    out, seen = [], set(i.lower() for i in ignore)
    for key, title, _risk, _d in chosen:
        check()
        log(f"Checking {title.lower()}")
        part = []
        ANALYSERS[key](ctx, part, check)
        part = [i for i in part if i["id"] not in seen and not seen.add(i["id"])]
        part = _validate(part, ctx)
        out += part
        if on_step:
            on_step(key, part)
    merged, by = [], {}                 # the same leftover in two places: one row that fixes both
    for i in out:
        k = (i["cat"], i["title"].lower(), i["why"], i["machine"], bool(i.get("locked")))
        if k in by:
            by[k].setdefault("also", []).append(i)
        else:
            by[k] = i
            merged.append(i)
    order = {k: n for n, (k, _t, _r, _d) in enumerate(RULES)}
    merged.sort(key=lambda i: (order.get(i["cat"], 99), i["title"].lower()))
    rep = report_scan(env, inv, chosen, merged, time.time() - t0)
    return merged, rep


def report_scan(env, inv, rules, issues, secs):
    lines = ["Orbit registry scan", "=" * 19, time.strftime("%Y-%m-%d %H:%M:%S"),
             f"System: {env['windows']} (build {env['build']}), {env['arch']}",
             f"User: {env['domain']}\\{env['user']} ({'administrator' if env['admin'] else 'standard rights'})",
             f"Registry views: 64-bit{' and 32-bit' if env['view32'] else ''}",
             f"Installed programs: {len(inv)}", f"Scan time: {secs:.1f} s", ""]
    for key, title, risk, _d in rules:
        items = [i for i in issues if i["cat"] == key]
        lines.append(f"[{title}] {len(items)} found, {risk} risk")
        for i in items:
            loc = full_path(i["hive"], i["path"]) + ("" if i["value"] is None else f"  value: {i['value'] or '(Default)'}")
            lines.append(f"  - {i['title']}: {i['why']}")
            lines.append(f"      {i['kind']}; confidence {i['confidence']}; risk {i['risk']}"
                         + (f"; owner {i['owner']}" if i.get("owner") else "")
                         + (f"; {i['deps']} related" if i.get("deps") else ""))
            lines.append(f"      {loc}")
            for a in i.get("also", []):
                lines.append(f"      {full_path(a['hive'], a['path'])}" +
                             ("" if a["value"] is None else f"  value: {a['value'] or '(Default)'}"))
        lines.append("")
    return "\r\n".join(lines)


# ---- steps 12-19: fixing ------------------------------------------------------------------------------
def still_there(issue):
    """Step 14: the entry still exists and is still broken."""
    h, p, v = issue["hive"], issue["path"], issue["value"]
    if v is None:
        if not _exists(h, p):
            return False
    elif not _value_exists(h, p, v):
        return False
    rc = issue.get("recheck")
    try:
        return bool(rc()) if rc else True
    except Exception:
        return False


def _run(args, timeout=60):
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    p = subprocess.run(args, capture_output=True, timeout=timeout, creationflags=flags)
    return p.returncode, (p.stdout or b"").decode("mbcs", "replace") + (p.stderr or b"").decode("mbcs", "replace")


def _export(key, tmp):
    rc, msg = _run(["reg", "export", key, tmp, "/y"])
    if rc != 0 or not os.path.isfile(tmp):
        raise RuntimeError(f"couldn't back up {key}: {msg.strip()[:200]}")
    with open(tmp, "rb") as fh:
        text = fh.read().decode("utf-16", "replace").lstrip("\ufeff")
    return (text.split("\n", 1)[1] if text.startswith("Windows Registry Editor") else text).strip("\r\n")


def _write_reg(path, chunks):
    data = "Windows Registry Editor Version 5.00\r\n\r\n" + "\r\n\r\n".join(chunks) + "\r\n"
    with open(path, "wb") as fh:
        fh.write(b"\xff\xfe" + data.encode("utf-16-le"))


def backup(issues, folder):
    """Step 13: export every key the issues touch into one .reg file. Returns (its path,
    {key: its exported text}). Raises RuntimeError if any key can't be exported, so nothing is
    removed."""
    os.makedirs(folder, exist_ok=True)
    keys = list(dict.fromkeys(full_path(i["hive"], i["path"]) for i in issues))
    stamp = time.strftime("%Y%m%d-%H%M%S")
    dest, n = os.path.join(folder, f"Registry-{stamp}.reg"), 1
    while os.path.exists(dest):                  # (two fixes in one second: never overwrite a backup)
        n += 1
        dest = os.path.join(folder, f"Registry-{stamp}-{n}.reg")
    tmp = os.path.join(folder, f".part-{stamp}.reg")
    chunks = {}
    try:
        for k in keys:
            chunks[k] = _export(k, tmp)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    _write_reg(dest, list(chunks.values()))
    return dest, chunks


def _gone(issue):
    """Step 16: the change really happened."""
    h, p, v = issue["hive"], issue["path"], issue["value"]
    if issue.get("service"):
        return not _exists(h, p) or _value(h, p, "DeleteFlag") == 1
    return not _exists(h, p) if v is None else not _value_exists(h, p, v)


def _delete(issue):
    h, p, v = issue["hive"], issue["path"], issue["value"]
    if issue.get("service"):
        rc, msg = _run(["sc.exe", "delete", issue["service"]])
        if rc not in (0, 1072):              # 1072: already marked for deletion
            raise OSError(rc, msg.strip()[:200] or "the Service Control Manager refused")
        return
    if v == "" and issue["cat"] == "ext" and _counts(h, p) == (0, 1):
        v = issue["value"] = None             # the broken link was all it held: an empty key helps no one
    if v is None:
        parent, _sep, leaf = p.rpartition("\\")
        k = winreg.OpenKey(h, parent, 0, winreg.KEY_ALL_ACCESS | VIEW)
        try:
            rc = _adv.RegDeleteTreeW(ctypes.c_void_p(k.handle).value, leaf)
            if rc not in (0, 2):
                raise OSError(rc, ctypes.FormatError(rc))
        finally:
            winreg.CloseKey(k)
        if _exists(h, p):
            winreg.DeleteKeyEx(h, p, VIEW, 0)
    else:
        k = winreg.OpenKey(h, p, 0, winreg.KEY_SET_VALUE | VIEW)
        try:
            winreg.DeleteValue(k, v)
        finally:
            winreg.CloseKey(k)


def fix(issues, folder, log=lambda s: None):
    """Steps 13-19 for the approved issues. Returns a dict: backup (file or None), fixed,
    skipped (no longer there or no longer broken), failed [(issue, error)], stopped (left
    alone because their group failed), rolled_back, unrecovered, report (final report file)."""
    issues = [x for i in issues for x in [i] + i.get("also", [])]
    res = {"backup": None, "fixed": [], "skipped": [], "failed": [], "stopped": [], "rolled_back": [],
           "unrecovered": [], "report": None}
    todo = []
    for i in issues:                                           # step 14
        (todo if still_there(i) else res["skipped"]).append(i)
    log(f"Rechecked {len(issues)} entries: {len(todo)} still need fixing")
    if todo:
        log(f"Backing up {len(todo)} entries...")
        res["backup"], chunks = backup(todo, folder)          # step 13 (raises: nothing changed)
        log(f"Backup saved: {res['backup']}")
        groups = {}
        for i in todo:
            groups.setdefault(i["group"], []).append(i)
        for g, items in groups.items():                        # step 15, a group at a time
            items.sort(key=lambda i: (i["value"] is None, bool(i.get("service"))))   # references before keys
            done = []
            for n, i in enumerate(items):
                try:
                    if i["value"] is not None and not _value_exists(i["hive"], i["path"], i["value"]):
                        done.append(i)
                        continue
                    _delete(i)
                    if not _gone(i):                           # step 16
                        raise OSError(0, "it was still there afterwards")
                    done.append(i)
                except OSError as e:                           # step 18
                    res["failed"].append((i, e))
                    res["stopped"] += items[n + 1:]
                    if done:
                        ok = _rollback(done, chunks, folder)
                        (res["rolled_back"] if ok else res["unrecovered"]).extend(done)
                        log(f"Rolled back {len(done)} related change(s)" if ok
                            else f"Couldn't roll back {len(done)} related change(s)")
                    done = []
                    break
            res["fixed"] += done                               # step 17
    res["report"] = _final_report(res, folder)                 # step 19
    return res


def _rollback(done, chunks, folder):
    keys = list(dict.fromkeys(full_path(i["hive"], i["path"]) for i in done))
    tmp = os.path.join(folder, f".rollback-{time.strftime('%H%M%S')}.reg")
    try:
        _write_reg(tmp, [chunks[k] for k in keys if k in chunks])
        rc, _msg = _run(["reg", "import", tmp], timeout=120)
        return rc == 0
    except (OSError, subprocess.SubprocessError):
        return False
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def _final_report(res, folder):
    lines = ["Orbit registry fix", "=" * 18, time.strftime("%Y-%m-%d %H:%M:%S"),
             f"Backup: {res['backup'] or '(nothing needed one)'}", "",
             f"Fixed: {len(res['fixed'])}", f"Skipped (already gone or working again): {len(res['skipped'])}",
             f"Failed: {len(res['failed'])}", f"Stopped with a failed related change: {len(res['stopped'])}",
             f"Rolled back: {len(res['rolled_back'])}", f"Could not be rolled back: {len(res['unrecovered'])}", ""]

    def row(tag, i, extra=""):
        loc = full_path(i["hive"], i["path"]) + ("" if i["value"] is None else f"  value: {i['value'] or '(Default)'}")
        lines.append(f"[{tag}] {RULE_TITLE.get(i['cat'], i['cat'])}: {i['title']}{extra}")
        lines.append(f"      {loc}")
    for i in res["fixed"]:
        row("fixed", i)
    for i, e in res["failed"]:
        row("FAILED", i, f" ({e})")
    for i in res["stopped"]:
        row("stopped", i)
    for i in res["rolled_back"]:
        row("rolled back", i)
    for i in res["unrecovered"]:
        row("NOT RECOVERED", i, " (restore it from the backup above)")
    for i in res["skipped"]:
        row("skipped", i)
    prune(folder, "Report-")
    try:
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"Report-{time.strftime('%Y%m%d-%H%M%S')}.txt")
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write("\r\n".join(lines) + "\r\n")
        return path
    except OSError:
        return None


def prune(folder, prefix, keep=20):
    """Delete all but the newest `keep` files named prefix*.txt in folder."""
    try:
        names = sorted(n for n in os.listdir(folder) if n.startswith(prefix) and n.endswith(".txt"))
        for n in names[:-keep]:
            os.remove(os.path.join(folder, n))
    except OSError:
        pass


def save_report(text, folder):
    """Step 11: the scan report as a text file. Returns its path or None."""
    prune(folder, "Scan-")
    try:
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"Scan-{time.strftime('%Y%m%d-%H%M%S')}.txt")
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write(text + "\r\n")
        return path
    except OSError:
        return None


def restore(reg_file):
    rc, msg = _run(["reg", "import", reg_file], timeout=120)
    return rc == 0, msg.strip()[:300]
