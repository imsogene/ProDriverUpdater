# Publish a new version of Orbit (formerly PRO Driver Updater), so the app's Settings > About update panel
# can install it.
#
#   1. Raise APP_VERSION in pdu_core.py (e.g. "1.2.0"), commit and push.
#   2. Run:  powershell -ExecutionPolicy Bypass -File .\release.ps1
#            (optional: -Notes "- Faster scans`n- New update panel")
#
# It builds Orbit as a folder and zips it (Orbit.zip: what the folder build updates from), then
# the single-file Orbit.exe (for copies built before the folder), writes a .sha256 for each (the
# app checks downloads against them), adds the single file again as DriverUpdater.exe(.sha256)
# so copies from before the rename (1.2.0 and older, which look for that name) can still update,
# tags the commit (v1.2.0) and pushes the tag. With the GitHub CLI ('gh') signed in it also
# publishes the release; otherwise it opens GitHub's "new release" page and the folder with all
# six files, ready to drag in. The repository must be public for the app to see releases.
param([string]$Notes = "")

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot
$repo = "imsogene/ProDriverUpdater"

$m = Select-String -Path "pdu_core.py" -Pattern '^APP_VERSION = "([0-9][0-9.]*)"' | Select-Object -First 1
if (-not $m) { throw "APP_VERSION not found in pdu_core.py" }
$version = $m.Matches[0].Groups[1].Value
$tag = "v$version"
Write-Host "Releasing Orbit $version ($tag)" -ForegroundColor Cyan

# The release must match what is on GitHub: no uncommitted changes, everything pushed.
if (git status --porcelain --untracked-files=no) { throw "There are uncommitted changes. Commit (and push) them first." }
git fetch --quiet origin
if ((git rev-list --count "@{u}..HEAD") -ne "0") { throw "Some commits are not pushed yet. Run 'git push' first." }
if (git ls-remote --tags origin "refs/tags/$tag") { throw "$tag already exists on GitHub. Raise APP_VERSION first." }

# Build (the build script's pauses are skipped with NOPAUSE): the folder, then the single file
$started = Get-Date
$env:NOPAUSE = "1"
cmd /c "`"$PSScriptRoot\build_exe.bat`""          # full path: some shells don't search the current folder
if ($LASTEXITCODE -ne 0) { throw "The folder build failed (see above)." }
$app = Get-Item "Orbit\Orbit.exe" -ErrorAction SilentlyContinue
if (-not $app -or $app.LastWriteTime -lt $started) { throw "The build didn't produce a new Orbit folder." }
$out = Join-Path $PSScriptRoot "release\$tag"
New-Item -ItemType Directory -Force -Path $out | Out-Null
$zip = Join-Path $out "Orbit.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $PSScriptRoot "Orbit") -DestinationPath $zip    # (holds Orbit\Orbit.exe, Orbit\_internal)
$started = Get-Date
cmd /c "`"$PSScriptRoot\build_exe.bat`" onefile"
if ($LASTEXITCODE -ne 0) { throw "The single-file build failed (see above)." }
$exe = Get-Item "Orbit.exe" -ErrorAction SilentlyContinue
if (-not $exe -or $exe.LastWriteTime -lt $started) { throw "The build didn't produce a new Orbit.exe." }

# Release files, each with its SHA-256
function Add-Release($path, $name) {
    $target = Join-Path $out $name
    if ($path -ne $target) { Copy-Item $path $target -Force }
    $h = (Get-FileHash $target -Algorithm SHA256).Hash.ToLower()
    [System.IO.File]::WriteAllText("$target.sha256", "$h  $name`n")
    Write-Host "  $name  $([math]::Round((Get-Item $target).Length / 1MB, 1)) MB  SHA-256 $h"
    return @($target, "$target.sha256")
}
$files = @()
$files += Add-Release $zip "Orbit.zip"
foreach ($name in @("Orbit.exe", "DriverUpdater.exe")) {     # the old name: for 1.2.0 and older
    $files += Add-Release $exe.FullName $name
}
Remove-Item $exe.FullName -Force                     # (the folder is the build kept here)

# Tag the commit and push the tag
git tag -a $tag -m "Orbit $version"
git push origin $tag

$title = "Orbit $version"
if (Get-Command gh -ErrorAction SilentlyContinue) {
    $notesFile = Join-Path $out "notes.md"
    [System.IO.File]::WriteAllText($notesFile, $(if ($Notes) { $Notes } else { "Version $version" }))
    gh release create $tag @files `
        --repo $repo --title $title --notes-file $notesFile
    Write-Host "Published: https://github.com/$repo/releases/tag/$tag" -ForegroundColor Green
} else {
    $url = "https://github.com/$repo/releases/new?tag=$tag&title=" + [uri]::EscapeDataString($title)
    Start-Process $url
    Start-Process explorer.exe $out
    Write-Host ""
    Write-Host "Last step, in the browser page that just opened:" -ForegroundColor Yellow
    Write-Host "  1. Drag ALL SIX files from the folder that opened into 'Attach binaries':"
    Write-Host "       Orbit.zip, Orbit.zip.sha256, Orbit.exe, Orbit.exe.sha256,"
    Write-Host "       DriverUpdater.exe, DriverUpdater.exe.sha256"
    Write-Host "       (the zip updates the folder build; the exes update older single-file copies)"
    Write-Host "  2. Write what's new (one change per line, starting with '- ')."
    Write-Host "  3. Press 'Publish release'."
}
