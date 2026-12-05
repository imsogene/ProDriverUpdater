# Handoff: Orbit, formerly PRO Driver Updater (as of 4 Dec 2026)

## The rename to Orbit (4 Dec 2026, not released yet)
- The name the user sees is `APP_NAME = "Orbit"` in `pdu_core.py`. Every title, message and tooltip uses it.
- **The mark:** a black hole with a tilted ring round it. In the app it's `draw_orbit_glyph` (top tab bar and
  sidebar); the window/taskbar icon is `APP_ICON_PNG` in `pdu_art.py` and `app_icon.ico` (the exe's icon),
  both made by `tools/make_orbit_icon.py` (needs Pillow).
- **Kept on purpose, don't rename:** the GitHub repo `imsogene/ProDriverUpdater` (1.2.0 only accepts downloads
  from that address), the Task Scheduler folder `\PRO Driver Updater\` (delays and schedules made by older
  versions live there) and `%APPDATA%\ProDriverUpdater` (settings and history).
- **Self-update:** the build is now `Orbit.exe`. `release.ps1` attaches it under both names (`Orbit.exe` and
  `DriverUpdater.exe`, each with its `.sha256`) so copies from before the rename still update. The app looks
  for `Orbit.exe` first and falls back to the old name.
- The single-instance check now matches only Tk windows titled "Orbit", so another program called Orbit
  can't block the app from opening.

## Where things stand
- **Released:** v1.2.0 is published on GitHub (https://github.com/imsogene/ProDriverUpdater, public repo). The exe and its `.sha256` are attached. The app's update panel finds the release, downloads it and verifies the checksum.
- **Code:** three files (Python 3.14 + Tkinter): `driver_updater.py`, the window and every page (run this one); `pdu_core.py`, the work without any window (drivers, winget, clean-up, uninstalling, startup apps, history, settings, scheduled checks, `APP_VERSION`); `pdu_art.py`, embedded artwork data only. The window does `from pdu_core import *`.
- **Ideas list:** `ROADMAP.md` marks what shipped (✅) and what is still open.

## What 1.2.0 added (commits bcffb07..8b86d7d, plus ad29b3f..1e8f85d before them)
| Feature | Where in the code (search for) |
|---|---|
| Restore points: clearer messages, turn System Protection on, Open System Restore link | `create_restore_point`, `enable_system_protection`, `open_system_restore` |
| Skip this version (all four updater pages) | `ProgramsTab._skip` / `_unskip`, settings key `skip` |
| Delay start for startup apps | `set_startup_delay`, `startup_delays` (Task Scheduler folder `\PRO Driver Updater\`) |
| Shutdown Scheduler: restart, sleep, hibernate, last-minute warning | `schedule_power`, `_register_power_task`, `ShutdownTab._show_warning` |
| Ctrl+K command palette | `palette_items`, `CommandPalette` |
| Uninstaller leftovers | `find_leftovers`, `LeftoversDialog`, `remove_registry_key` (`.reg` backups go in `%APPDATA%\ProDriverUpdater\Backups`) |
| Deep scan: Send to Recycle Bin | `JunkTab.recycle_item`, `recycle` |
| Monitor alerts and temperatures | `AlertWatcher` (`app.alerts`), `read_sensors`, `windows_popup`, settings key `alerts` |
| Health score and automatic check | `health_score`, `HealthRing`, `set_check_schedule` / `check_schedule`, `--scheduled-check` in `main()` |
| Startup impact | `boot_impact`, `parse_startup_info`, `impact_level`, `match_impact` |
| Activity history with Undo | `add_history`, `load_history`, `undo_history_worker`, `HistoryDialog`, `App.undo_on_page`; stored in `%APPDATA%\ProDriverUpdater\history.json` |

## Not verified yet (check these first)
1. **Startup impact on real data.** It reads `C:\Windows\System32\wdi\LogFiles\StartupInfo\*.xml`, which only an administrator can read. The parser was tested only on a sample file in the format I expected. Run the app as admin, open Startup Apps, and check that the Impact column fills in. If it shows "-" everywhere, look at a real XML file and fix `parse_startup_info`.
2. **Making a restore point** (it needs a UAC prompt). Install one driver update as admin and check that the log says "Restore point created".
3. **The full self-update swap** (close, replace the exe, restart). It worked for 1.1.0, but wasn't run again for 1.2.0.
4. **A real scheduled run.** The task was created, read back and removed in tests, and the end of a run was simulated. Set "Automatic check" to daily at a time a few minutes away, or run the task in Task Scheduler, and watch the app start minimised, check, notify and close.

## How to work on it
- **Run:** `py -3.14 driver_updater.py`. Use Python 3.14, not 3.15 (3.15's Tk leaks canvas memory).
- **Type check:** `pyright --outputjson driver_updater.py pdu_core.py pdu_art.py`. Keep it at 0 errors.
- **Build:** `build_exe.bat` produces `DriverUpdater.exe` (set `NOPAUSE=1` to skip the pauses).
- **Release:**
  1. Raise `APP_VERSION` in `pdu_core.py`, then commit and push.
  2. Run `powershell -ExecutionPolicy Bypass -File .\release.ps1 -Notes "..."`. It builds, writes the SHA-256, pushes the tag and opens the GitHub release page.
  3. Drag in both files by hand (the exe is too big for Claude to upload), then press Publish.
- **Testing approach that worked:**
  - Write small scripts that patch `du.save_settings` (and `du.windows_popup` / `du.set_check_schedule` when needed). A function in `pdu_core` that calls another core function sees only a patch made on `pdu_core` itself (`import pdu_core; pdu_core.save_settings = ...`).
  - Start `du.App()`, drive it with `app.after(...)`, take screenshots, and check that `%APPDATA%\ProDriverUpdater\crash.log` didn't change.
  - Use the `DRIVER_UPDATER_SETTINGS` environment variable to send settings and history to a temp folder.
- **This PC has a faulty CPU core** (P-core 2, logical CPUs 4–5). It causes "impossible" Python errors. Keep tests off those CPUs with affinity mask `0xFFFFFFCF`. In PowerShell 5.1, set it as `[IntPtr][long]4294967247`; the hex form is read as a negative number and fails. If an odd error appears in code you didn't touch, rerun before debugging.
- **PowerShell gotcha:** don't name helper functions `R` (it's a built-in alias for Invoke-History). Prefer a Python patch script for multi-line replacements.

## Ideas for next (from ROADMAP.md)
- **Drivers backup/export** (`pnputil /export-driver`). The user skipped it for 1.2.0.
- Scheduled quick clean of the safe categories; update queue with retry; batch uninstall queue.
- Welcome page "smart suggestion" card; tray icon with an update badge.
- Small polish: the Startup list's "On" column header is clipped. The Dashboard header now takes 3 lines on narrow windows; it could be made more compact.
