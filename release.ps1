<#
.SYNOPSIS
    Automated Test, Slim PyInstaller Build, ZIP Packaging & GitHub Release Pipeline
    for CNT STAFF TIME AUTOMATION (OHM282/LeaveAutomation-CNT).

.EXAMPLE
    .\release.ps1 -Version "1.5.3" -DryRun
    .\release.ps1 -Version "1.5.3" -Changelog "- Upgrade Total/DEMO formulas`n- Slim EXE"
#>
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\d+\.\d+\.\d+$')]
    [string]$Version,

    [string]$Changelog = "",
    [string]$CommitMessage = "",
    [switch]$DryRun,
    [switch]$SkipBuild,
    [switch]$SkipGitHub
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RepoRoot

$TagName = "v$Version"
$GhExe = "C:\Program Files\GitHub CLI\gh.exe"
$GitHubRepo = "OHM282/LeaveAutomation-CNT"
$GDriveFolderUrl = "https://drive.google.com/drive/folders/1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8"

function Assert-LastExit {
    param([string]$StepName)
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[ERROR] Step '$StepName' failed with exit code $LASTEXITCODE" -ForegroundColor Red
        exit $LASTEXITCODE
    }
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  CNT Leave Automation Release Pipeline :: $TagName" -ForegroundColor Cyan
if ($DryRun) { Write-Host "  MODE: DRY-RUN (No git commit/push or GitHub Release)" -ForegroundColor Yellow }
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Pre-flight: stop any running LeaveAutomation.exe & check APP_VERSION sync
$running = Get-Process -Name "LeaveAutomation" -ErrorAction SilentlyContinue
if ($running) {
    Write-Host "[1/6] Stopping running LeaveAutomation.exe..." -ForegroundColor Yellow
    $running | Stop-Process -Force
    Start-Sleep -Milliseconds 500
}

$appPyContent = Get-Content -Path (Join-Path $RepoRoot "app.py") -Raw -Encoding UTF8
if ($appPyContent -notmatch "APP_VERSION\s*=\s*`"$Version`"") {
    Write-Host "[ERROR] APP_VERSION in app.py does not match -Version '$Version'!" -ForegroundColor Red
    exit 1
}
Write-Host "[1/6] Pre-flight OK: APP_VERSION == $Version" -ForegroundColor Green

# 2. Quality Gate: py_compile + test_rules.py + unittest discover
Write-Host "[2/6] Running syntax check & full test suite..." -ForegroundColor Cyan
$pyFiles = @(
    "time_rules.py", "excel_engine.py", "leave_processor.py",
    "period_engine.py", "guided_wizard.py",
    "app.py", "cntiweb_sync.py", "cntiweb_dialog.py",
    "fluent_ui.py", "auto_updater.py", "test_rules.py"
) | Where-Object { Test-Path (Join-Path $RepoRoot $_) }

& python -m py_compile @pyFiles
Assert-LastExit "py_compile"

& python test_rules.py
Assert-LastExit "test_rules.py"

& python -m unittest discover -s tests -v
Assert-LastExit "unittest discover"
Write-Host "[2/6] All tests PASSED 100%!" -ForegroundColor Green

# 3. Clean PyInstaller Build
$ExePath = Join-Path $RepoRoot "dist\LeaveAutomation.exe"
if (-not $SkipBuild) {
    Write-Host "[3/6] Building standalone LeaveAutomation.exe via PyInstaller..." -ForegroundColor Cyan
    & python -m PyInstaller --clean -y LeaveAutomation.spec
    Assert-LastExit "PyInstaller"
} else {
    Write-Host "[3/6] Skipping PyInstaller build (-SkipBuild)" -ForegroundColor Yellow
}

if (-not (Test-Path $ExePath)) {
    Write-Host "[ERROR] Built executable not found at $ExePath" -ForegroundColor Red
    exit 1
}

$exeSizeBytes = (Get-Item $ExePath).Length
$exeSizeMB = [math]::Round($exeSizeBytes / 1MB, 2)
Write-Host "[3/6] Build OK: LeaveAutomation.exe = $exeSizeMB MB ($exeSizeBytes bytes)" -ForegroundColor Green

# 4. Package LeaveAutomation.zip + SHA256 + update version.json
Write-Host "[4/6] Packaging LeaveAutomation.zip and updating version.json..." -ForegroundColor Cyan
$env:REL_VERSION = $Version
$env:REL_CHANGELOG = $Changelog
$env:REL_DRYRUN = if ($DryRun) { "1" } else { "0" }
@'
import hashlib, json, os, zipfile
from datetime import date

root = os.getcwd()
version = os.environ["REL_VERSION"]
changelog_arg = os.environ.get("REL_CHANGELOG", "").strip()
dry_run = os.environ.get("REL_DRYRUN") == "1"

exe_path = os.path.join(root, "dist", "LeaveAutomation.exe")
zip_path = os.path.join(root, "LeaveAutomation.zip")
ver_path = os.path.join(root, "version.json")

with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
    zf.write(exe_path, arcname="LeaveAutomation.exe")

zip_size = os.path.getsize(zip_path)
h = hashlib.sha256()
with open(zip_path, "rb") as f:
    for chunk in iter(lambda: f.read(1024 * 1024), b""):
        h.update(chunk)
sha256 = h.hexdigest()

existing = {}
if os.path.exists(ver_path):
    try:
        with open(ver_path, "r", encoding="utf-8") as f:
            existing = json.load(f)
    except Exception:
        existing = {}

manifest = {
    "version": version,
    "tag_name": f"v{version}",
    "release_name": f"CNT Leave Automation v{version}",
    "published_at": date.today().isoformat(),
    "file_name": "LeaveAutomation.zip",
    "file_id": existing.get("file_id", "1CeXTUFmBptL2zfhO69u6-asNuYD1DMlC"),
    "file_size": zip_size,
    "sha256": sha256,
    "changelog": changelog_arg or existing.get("changelog", f"Release v{version}"),
}

if not dry_run:
    with open(ver_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
        f.write("\n")

print(f"ZIP_SIZE_MB={zip_size / (1024*1024):.2f}")
print(f"ZIP_SIZE={zip_size}")
print(f"ZIP_SHA256={sha256}")
'@ | & python -
Assert-LastExit "Package ZIP & version.json"

if ($DryRun) {
    Write-Host "[5/6] Dry-run complete! Skipping git commit/push and GitHub Release." -ForegroundColor Yellow
    Write-Host "[6/6] Verify dist\LeaveAutomation.exe manually, then re-run without -DryRun." -ForegroundColor Yellow
    exit 0
}

# 5. Git Commit & Push (never staging settings.json)
Write-Host "[5/6] Staging release files, committing, and pushing to origin/main..." -ForegroundColor Cyan
$stageTargets = @(
    "time_rules.py", "excel_engine.py", "leave_processor.py",
    "period_engine.py", "guided_wizard.py",
    "app.py", "cntiweb_sync.py", "cntiweb_dialog.py", "fluent_ui.py", "auto_updater.py",
    "test_rules.py", "LeaveAutomation.spec", "release.ps1",
    ".gitignore", "CHANGELOG.md", "RELEASE_NOTES.md", "version.json",
    ".agents/skills/cnt-leave-automation/SKILL.md"
) | Where-Object { Test-Path (Join-Path $RepoRoot $_) }

& git add -- @stageTargets
Assert-LastExit "git add"

$stagedDiff = & git diff --cached --name-only
if ($stagedDiff) {
    $msg = if ($CommitMessage) { $CommitMessage } else { "release($TagName): CNT Leave Automation $TagName" }
    & git commit -m $msg
    Assert-LastExit "git commit"
} else {
    Write-Host "  (No staged source changes to commit)" -ForegroundColor DarkGray
}

& git push origin main
Assert-LastExit "git push"

# 6. Publish GitHub Release
if (-not $SkipGitHub) {
    Write-Host "[6/6] Publishing GitHub Release $TagName to $GitHubRepo..." -ForegroundColor Cyan
    if (-not (Test-Path $GhExe)) {
        Write-Host "[ERROR] GitHub CLI not found at $GhExe" -ForegroundColor Red
        exit 1
    }
    $notesText = if ($Changelog) { $Changelog } else { "Release $TagName" }
    & $GhExe release create $TagName LeaveAutomation.zip version.json --repo $GitHubRepo --title "CNT Leave Automation $TagName" --notes $notesText
    Assert-LastExit "gh release create"

    & $GhExe release view $TagName --repo $GitHubRepo --json tagName,url,assets
    Assert-LastExit "gh release view"
} else {
    Write-Host "[6/6] Skipping GitHub Release (-SkipGitHub)" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  RELEASE $TagName PUBLISHED SUCCESSFULLY!" -ForegroundColor Green
Write-Host "  GitHub : https://github.com/$GitHubRepo/releases/tag/$TagName" -ForegroundColor Green
Write-Host "  GDrive : $GDriveFolderUrl (upload LeaveAutomation.zip + version.json if mirroring)" -ForegroundColor Yellow
Write-Host "============================================================" -ForegroundColor Green
