# Update an installed copy of the tool: pull the latest code, then re-run
# setup so the Resolve menu entries and dependencies match it.
#
# Pull ALONE is not enough and is actively dangerous: the presets are COPIES
# living in Resolve's Scripts folder, so a pull updates the launcher while
# leaving stale presets behind. Updating always means pull + setup.
$ErrorActionPreference = "Stop"
$PSNativeCommandUseErrorActionPreference = $false
# NB: ErrorActionPreference does NOT apply to native executables, so every
# git call below has to have its exit code checked by hand. Without that,
# a failed fetch falls through to a merge against the stale tracking ref
# and prints "Already up to date" at someone who just failed to update.

$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $AppDir

Write-Host ""
Write-Host "  LAB37 TOOLS: Resolve Whisper - update"
Write-Host "  ========================================"
Write-Host ""

if (-not (Test-Path (Join-Path $AppDir ".git"))) {
    Write-Host "  This install is not a git checkout (downloaded as a ZIP?), so it"
    Write-Host "  can't update itself. Re-install with:"
    Write-Host ""
    Write-Host "    git clone https://github.com/delarc0/resolve-whisper.git `"$AppDir.new`""
    Write-Host "    cd `"$AppDir.new`"; .\setup.ps1"
    Write-Host ""
    exit 1
}

if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Write-Host "  ERROR: git not found. Install it with: winget install --id Git.Git -e"
    exit 1
}

$venvPy = Join-Path $AppDir ".venv\Scripts\python.exe"
if (Test-Path -LiteralPath $venvPy) {
    # Do not import the checkout. The update may be repairing a broken edit.
    $probe = @'
import msvcrt, os, tempfile
path = os.path.join(tempfile.gettempdir(), 'resolve_whisper.lock')
with open(path, 'a+b') as lock:
    lock.seek(0)
    try:
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        raise SystemExit(1)
'@
    & $venvPy -I -c $probe
    if ($LASTEXITCODE -ne 0) {
        Write-Host "  Could not acquire the caption lock. Wait for any running job to finish."
        exit 1
    }
}

$before = (git log -1 --format='%h (%cs)')
Write-Host "  Current build: $before"

Write-Host "  Fetching..."
git fetch --quiet origin
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "  ERROR: could not reach GitHub. Check the network connection,"
    Write-Host "  then run this again."
    exit 1
}

# A checkout that tracks nothing fails the merge below with a message about
# divergence, which sends the reader looking for the wrong problem.
git rev-parse --abbrev-ref --symbolic-full-name "@{upstream}" 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "  ERROR: this copy isn't tracking a branch on GitHub, so there's"
    Write-Host "  nothing to update from. Send this to Erik:"
    Write-Host ""
    git status --short --branch
    exit 1
}

# Local edits are stashed, never discarded (see update.sh for the reasoning).
$stashed = $false
$changes = git status --porcelain
if ($LASTEXITCODE -ne 0) { throw "Cannot inspect local changes." }
if ($changes) {
    $stamp = Get-Date -Format "yyyy-MM-dd HH:mm"
    Write-Host "  Local changes found; setting them aside as 'pre-update $stamp'."
    git stash push -u -m "pre-update $stamp" | Out-Null
    if ($LASTEXITCODE -ne 0) {
        Write-Host ""
        Write-Host "  ERROR: could not set your local changes aside, so the update"
        Write-Host "  stopped rather than touching them. Send this to Erik:"
        Write-Host ""
        git status --short --branch
        exit 1
    }
    $stashed = $true
}
try {
    # --ff-only: refuse to invent a merge commit on a user's machine.
    git merge --ff-only "@{upstream}" --quiet 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host ""
        Write-Host "  ERROR: can't fast-forward (this checkout has diverged from origin)."
        Write-Host "  Send this to Erik:"
        Write-Host ""
        git status --short --branch
        exit 1
    }

    $after = (git log -1 --format='%h (%cs)')
    if ($before -eq $after) {
        Write-Host "  Already up to date ($after)."
    } else {
        Write-Host "  Updated: $before -> $after"
    }

    Write-Host ""
    Write-Host "  Re-running setup (dependencies + Resolve menu entries)..."
    Write-Host ""
    & (Join-Path $AppDir "setup.ps1")
    if ($LASTEXITCODE -ne 0) { throw "Setup failed. Run setup.ps1 again after fixing the error." }

    Write-Host "  Update complete. Build: $after"
    Write-Host "  Restart DaVinci Resolve, then run Workspace > Scripts > LAB37 Check."
} finally {
    if ($stashed) {
        # Setup prints ~40 lines, so the earlier notice has scrolled off.
        Write-Host ""
        Write-Host "  ----------------------------------------"
        Write-Host "   NOTE: you had local changes. They were set aside, not deleted."
        Write-Host "   Get them back with:  git stash pop"
        Write-Host "  ----------------------------------------"
    }
}
