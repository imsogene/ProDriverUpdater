# Publish a new version of PRO Driver Updater, so the app's Settings > About update panel
# can install it.
#
#   1. Raise APP_VERSION in driver_updater.py (e.g. "1.2.0"), commit and push.
#   2. Run:  powershell -ExecutionPolicy Bypass -File .\release.ps1
#            (optional: -Notes "- Faster scans`n- New update panel")
#
# It builds DriverUpdater.exe, writes DriverUpdater.exe.sha256 (the app checks downloads
# against it), tags the commit (v1.2.0) and pushes the tag. With the GitHub CLI ('gh')
# signed in it also publishes the release; otherwise it opens GitHub's "new release" page
# and the folder with both files, ready to drag in. The repository must be public for the
# app to see releases.
param([string]$Notes = "")

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot
$repo = "imsogene/ProDriverUpdater"

$m = Select-String -Path "driver_updater.py" -Pattern '^APP_VERSION = "([0-9][0-9.]*)"' | Select-Object -First 1
if (-not $m) { throw "APP_VERSION not found in driver_updater.py" }
$version = $m.Matches[0].Groups[1].Value
$tag = "v$version"
Write-Host "Releasing PRO Driver Updater $version ($tag)" -ForegroundColor Cyan

# The release must match what is on GitHub: no uncommitted changes, everything pushed.
if (git status --porcelain --untracked-files=no) { throw "There are uncommitted changes. Commit (and push) them first." }
git fetch --quiet origin
if ((git rev-list --count "@{u}..HEAD") -ne "0") { throw "Some commits are not pushed yet. Run 'git push' first." }
if (git ls-remote --tags origin "refs/tags/$tag") { throw "$tag already exists on GitHub. Raise APP_VERSION first." }

# Build (the build script's pauses are skipped with NOPAUSE)
$started = Get-Date
$env:NOPAUSE = "1"
cmd /c "`"$PSScriptRoot\build_exe.bat`""          # full path: some shells don't search the current folder
if ($LASTEXITCODE -ne 0) { throw "The build failed (see above)." }
$exe = Get-Item "DriverUpdater.exe" -ErrorAction SilentlyContinue
if (-not $exe -or $exe.LastWriteTime -lt $started) { throw "The build didn't produce a new DriverUpdater.exe." }

# Release files: the exe and its SHA-256
$out = Join-Path $PSScriptRoot "release\$tag"
New-Item -ItemType Directory -Force -Path $out | Out-Null
Copy-Item $exe.FullName (Join-Path $out "DriverUpdater.exe") -Force
$hash = (Get-FileHash (Join-Path $out "DriverUpdater.exe") -Algorithm SHA256).Hash.ToLower()
[System.IO.File]::WriteAllText((Join-Path $out "DriverUpdater.exe.sha256"), "$hash  DriverUpdater.exe`n")
Write-Host "Built: $([math]::Round($exe.Length / 1MB, 1)) MB, SHA-256 $hash"

# Tag the commit and push the tag
git tag -a $tag -m "PRO Driver Updater $version"
git push origin $tag

$title = "PRO Driver Updater $version"
if (Get-Command gh -ErrorAction SilentlyContinue) {
    $notesFile = Join-Path $out "notes.md"
    [System.IO.File]::WriteAllText($notesFile, $(if ($Notes) { $Notes } else { "Version $version" }))
    gh release create $tag (Join-Path $out "DriverUpdater.exe") (Join-Path $out "DriverUpdater.exe.sha256") `
        --repo $repo --title $title --notes-file $notesFile
    Write-Host "Published: https://github.com/$repo/releases/tag/$tag" -ForegroundColor Green
} else {
    $url = "https://github.com/$repo/releases/new?tag=$tag&title=" + [uri]::EscapeDataString($title)
    Start-Process $url
    Start-Process explorer.exe $out
    Write-Host ""
    Write-Host "Last step, in the browser page that just opened:" -ForegroundColor Yellow
    Write-Host "  1. Drag BOTH files from the folder that opened into 'Attach binaries':"
    Write-Host "       DriverUpdater.exe   and   DriverUpdater.exe.sha256"
    Write-Host "  2. Write what's new (one change per line, starting with '- ')."
    Write-Host "  3. Press 'Publish release'."
}
