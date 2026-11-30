# PRO Driver Updater: ideas to make every tab a power tool

Each idea builds on what the tab already does. Ideas marked ★ are the highest value for the effort.

## Welcome
- ★ **Smart suggestion card.** If the last scan is old, or something needs attention, put that card first and add a one-line reason ("3 driver updates found 2 days ago").
- **"Run all three" button.** Cleanup scan, then startup check, then app updates, with a single combined summary at the end.
- Remember which card was opened last and pre-select it with the keyboard.

## Dashboard
- ★ **Health score (0–100)** made up of pending updates, free space, startup load and the age of the last scan, with a trend line over weeks.
- ★ **Scheduled "Check everything"** (daily or weekly) using Windows Task Scheduler, with a toast notification when something is found.
- Click-through on every chart: a bar opens the page *filtered* to that item, not just the page.
- Export a one-page PC report (HTML/PDF) for support or before a reinstall.

## Drivers
- ★ **Restore point before installing** (Checkpoint-Computer), plus a one-click "roll back last driver" using the driver store.
- ★ **Driver backup/export** (`pnputil /export-driver`) to a folder, so drivers can be restored after a Windows reinstall.
- Show *why* a driver matters (device class, in use / not present) and hide drivers for devices that are no longer present (ghost devices), with an option to remove them.
- Vendor sources beyond Intel Wi-Fi: NVIDIA/AMD GPU driver version checks against their public release feeds.
- Per-driver "ignore this version" so a known-bad update stops being offered.

## Programs / Python / .NET / VC++
- ★ **Update queue with retry and a log**: update several programs in a row, skip failures, and show winget's exit codes in plain words.
- ★ **Pin / ignore a version** (winget pin), so apps you deliberately keep on an old version stop showing as outdated.
- Release notes / changelog link next to each update.
- .NET and VC++: flag runtimes that are **out of support** and runtimes that no installed app seems to use (safe-to-remove hints, never auto-removed).
- Python: list each interpreter's `pip list --outdated` per environment, and warn about Store-alias stubs.

## Cleanup (Quick clean + Deep scan)
- ★ **Large and duplicate file finder** in Deep scan (size buckets, same size + hash), with "open folder" and send-to-Recycle-Bin.
- ★ **Scheduled quick clean** of the safe categories only, with a size threshold.
- Show the space recovered over time (a running total), which also motivates using the app.
- Windows component store cleanup (`DISM /StartComponentCleanup`) and old Windows Update download cache, behind a clear "advanced" label.
- Exclusions list (folders or file types never to touch).

## Uninstaller
- ★ **Leftover scan after uninstalling**: registry keys, Program Files and AppData folders the uninstaller left behind, shown for review (never removed silently).
- ★ **Batch uninstall with a queue** that waits for each uninstaller and reports results.
- Sort and filter by "not used in N months" (from last-run / prefetch data), install date and size.
- Detect bundled/adware publishers and browser toolbars with a gentle flag.

## Shutdown Scheduler
- ★ **More actions**: restart, sleep, hibernate, sign out, plus "when a download/update finishes" or "when CPU has been idle for N minutes".
- Recurring schedules (every weeknight at 23:30).
- A 60-second on-screen warning with Postpone 10 min / Cancel before it fires.

## Startup Apps
- ★ **Startup impact measurement**: time each app's start cost (from the Windows boot performance log, or a measured delay), and sort by impact.
- ★ **Delay instead of disable**: start an app 1–2 minutes after sign-in rather than removing it.
- Include scheduled tasks and services that start at logon (read-only first, with clear labels).
- Online reputation hint for unknown publishers (signature + hash lookup link).

## Monitor
- ★ **Temperatures and clocks** (CPU/GPU via WMI/LibreHardwareMonitor where available), plus GPU load and VRAM.
- ★ **Alerts**: notify when CPU > X% for Y minutes, a drive drops under N GB free, or memory stays above 90%.
- Per-process drill-down: click a busy program to see its CPU/memory history, open its folder, or end it (with confirmation).
- Disk health (SMART status / wear level) and network throughput graphs.
- Record a session to a CSV for later comparison.

## Settings
- ★ **Accent colour and compact density** options, and "reduce motion" independent of the Windows setting.
- Choose which checks "Check everything" runs, and their schedule.
- Export/import settings (handy now that the project moves between PCs).
- A "diagnostics" button that zips the crash log and environment info.

## App-wide
- ★ **Command palette (Ctrl+K)**: jump to any page or action by typing (the Dashboard search already has most of the plumbing).
- ★ **Activity history**: one log of everything the app changed (installed, removed, cleaned, disabled), with undo where possible.
- Tray icon with a badge for pending updates and quick actions.
- Self-update check for the app itself.
