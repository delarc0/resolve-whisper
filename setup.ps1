# LAB37 TOOLS: Resolve Whisper (Windows installer)
# AI-powered captions for DaVinci Resolve Studio.
#
# Run from PowerShell:
#   cd path\to\resolve-whisper
#   powershell -ExecutionPolicy Bypass -File .\setup.ps1
#
# Windows uses the faster-whisper backend (CUDA if an NVIDIA GPU is present,
# otherwise CPU). The Mac mlx path is not used here.

param([switch]$SkipModelDownload)

$ErrorActionPreference = "Stop"
# Under PowerShell 7+ a non-zero native exit becomes a terminating error when
# ErrorActionPreference is Stop. Our tolerant exit-code checks (the import
# probe and the model pre-download) rely on non-zero NOT throwing, so disable
# that. Harmless on Windows PowerShell 5.1 (the variable is just ignored).
$PSNativeCommandUseErrorActionPreference = $false

Write-Host ""
Write-Host "  LAB37 TOOLS: Resolve Whisper (Windows)"
Write-Host "  AI-powered captions for DaVinci Resolve"
Write-Host "  ========================================"
Write-Host ""

$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# Reuse a supported environment even if the global Python has changed.
$venv = Join-Path $AppDir ".venv"
$venvPy = Join-Path $venv "Scripts\python.exe"
$python = $null
foreach ($cand in @($venvPy, "python", "py", "python3")) {
    $cmd = Get-Command $cand -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $cmd) { continue }
    $pyVer = & $cmd.Source -c "import sys; print(sys.version.split()[0]); sys.exit(not (3, 11) <= sys.version_info < (3, 15) or sys.maxsize < 2**32)"
    if ($LASTEXITCODE -eq 0 -and $pyVer) { $python = $cmd.Source; break }
}
if (-not $python) {
    Write-Host "  ERROR: Python 3.11 to 3.14 (64-bit) required."
    Write-Host "  Install Python 3.12 from python.org and tick 'Add python.exe to PATH'."
    exit 1
}
Write-Host "  Python $pyVer OK"

# --- ffmpeg (optional but recommended) ---
# The faster-whisper backend decodes audio itself (bundled PyAV), so ffmpeg
# isn't strictly required. It IS used for the duration probe fallback, which
# keeps the progress bar accurate on non-WAV renders. Install it if easy.
if (-not (Get-Command ffmpeg -ErrorAction SilentlyContinue)) {
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        Write-Host "  ffmpeg not found; installing via winget (optional)..."
        winget install --id Gyan.FFmpeg -e --accept-source-agreements --accept-package-agreements
        Write-Host "        NOTE: you may need a new terminal for ffmpeg to be on PATH."
    } else {
        Write-Host "  ffmpeg not found (optional). Get it from https://ffmpeg.org/download.html if the progress bar looks off."
    }
} else {
    Write-Host "  ffmpeg OK"
}

# --- GPU detection ---
# The Windows backend is faster-whisper (CTranslate2). For GPU it needs the
# CUDA cuBLAS + cuDNN libraries; the CUDA build of PyTorch ships those DLLs
# (and gives us the cuda-availability probe), and transcribe.py adds torch's
# lib dir to the DLL search path so CTranslate2 can load them. No NVIDIA GPU
# -> CPU-only install (works everywhere, slower on long timelines).
$hasNvidia = $false
if (Get-Command nvidia-smi -ErrorAction SilentlyContinue) {
    $gpus = & nvidia-smi --query-gpu=name --format=csv,noheader
    $hasNvidia = ($LASTEXITCODE -eq 0 -and [bool]$gpus)
}
if ($hasNvidia) {
    Write-Host "  NVIDIA GPU detected -> GPU (CUDA) mode"
} else {
    Write-Host "  No NVIDIA GPU detected -> CPU mode (slower on long timelines)"
}

Write-Host "  [1/4] Checking virtual environment..."
if ($python -ne $venvPy) {
    if (Test-Path -LiteralPath $venv) {
        $backup = "$venv.previous.$(Get-Date -Format yyyyMMddHHmmss)"
        Move-Item -LiteralPath $venv -Destination $backup
        Write-Host "         Previous environment saved at $backup"
    }
    & $python -m venv $venv
    if ($LASTEXITCODE -ne 0) { throw "Could not create the virtual environment." }
}

Write-Host "  [2/4] Updating dependencies and testing speech detection..."
& $venvPy -m pip install --quiet --upgrade pip
if ($LASTEXITCODE -ne 0) { throw "Could not upgrade pip." }
& $venvPy -m pip install --quiet --upgrade --upgrade-strategy eager -r (Join-Path $AppDir "requirements.txt")
if ($LASTEXITCODE -ne 0) { throw "Could not install requirements.txt." }
if ($hasNvidia) {
    Write-Host "         Installing CUDA PyTorch for CTranslate2..."
    & $venvPy -m pip install --quiet --upgrade --upgrade-strategy eager -r (Join-Path $AppDir "requirements-cuda.txt")
    if ($LASTEXITCODE -ne 0) { Write-Warning "GPU install failed. CPU transcription is still available." }
}
& $venvPy -m pip check
if ($LASTEXITCODE -ne 0) { throw "The installed dependencies conflict." }
& $venvPy -c "import sys; sys.path.insert(0, sys.argv[1]); from check import check_backend; check_backend()" $AppDir
if ($LASTEXITCODE -ne 0) { throw "Could not decode the sample and detect speech." }

# --- Resolve Scripts folder ---
# Windows Resolve reads Edit-page menu scripts from %APPDATA%\...\Fusion\Scripts\Edit.
$ResolveScripts = Join-Path $env:APPDATA "Blackmagic Design\DaVinci Resolve\Support\Fusion\Scripts\Edit"

Write-Host "  [3/4] Installing Lua launchers to Resolve..."
New-Item -ItemType Directory -Force -Path $ResolveScripts | Out-Null
# Remove legacy installs. The old Windows installer put an in-process Tk stub
# in Scripts\Utility; it runs inside Resolve and freezes it, and Resolve 21
# shows Utility scripts in the menu again, so users can click the wrong entry.
$legacyUtility = Join-Path $env:APPDATA "Blackmagic Design\DaVinci Resolve\Support\Fusion\Scripts\Utility"
foreach ($stale in @(
    (Join-Path $legacyUtility "LAB37 Resolve Whisper.py"),
    (Join-Path $legacyUtility "resolve_whisper_path.txt"),
    (Join-Path $ResolveScripts "_launcher.lua")
)) {
    Remove-Item -Force -ErrorAction SilentlyContinue $stale
}
foreach ($p in @("LAB37 Reels.lua", "LAB37 Podcast.lua", "LAB37 Auto.lua", "LAB37 Custom.lua", "LAB37 Check.lua", "LAB37 Update.lua")) {
    Copy-Item -Force (Join-Path $AppDir "presets\$p") $ResolveScripts
}
# Pointer file: presets read this to find the install dir (and the shared
# preset_launch.lua that lives there).
[IO.File]::WriteAllText((Join-Path $ResolveScripts "resolve_whisper_path.txt"), $AppDir)

# Pre-create the captions output dir referenced in the finish message.
$captionsDir = Join-Path ([Environment]::GetFolderPath("Desktop")) "Captions"
New-Item -ItemType Directory -Force -Path $captionsDir | Out-Null

if ($SkipModelDownload) {
    Write-Host "  [4/4] Models will download on first use."
} else {
    Write-Host "  [4/4] Preparing models (~3 GB each, plus 317 MB for Swedish timing)..."
# Pre-fetch the model the shipped presets actually use. The Swedish presets
# route to KB-Whisper, so fetching only large-v3 left a second ~3 GB download
# to happen mid-run, after the timeline audio had already been rendered.
$dl = @"
import sys
sys.path.insert(0, sys.argv[1])
from faster_whisper import WhisperModel
import config
names = {config.MODEL_SIZE}
if config.cfg.get('use_kb_whisper', True):
    names.add(config.KB_WHISPER_CT2)
for n in sorted(names):
    print('  downloading', n)
    WhisperModel(n, device='cpu', compute_type='int8')
if config.cfg['align_swedish']:
    from alignment import prepare_model
    prepare_model()
"@
& $venvPy -c $dl $AppDir
if ($LASTEXITCODE -eq 0) { Write-Host "         Model ready." } else { Write-Host "         Model will download on first use instead." }

}

$build = (& $venvPy (Join-Path $AppDir "version.py") 2>$null)
if (-not $build) { $build = "unknown" }

Write-Host ""
Write-Host "  ========================================"
Write-Host "   SETUP COMPLETE  (build $build)"
Write-Host "  ========================================"
Write-Host ""
Write-Host "  How to use:"
Write-Host "    1. Open DaVinci Resolve Studio"
Write-Host "    2. Select a timeline, set in/out points (I and O)"
Write-Host "    3. Workspace > Scripts > LAB37 (pick a preset)"
Write-Host "       (on some Resolve versions they sit under an Edit submenu)"
Write-Host "       - LAB37 Reels    -- single-line SRT, 1-3 words, no punctuation"
Write-Host "       - LAB37 Podcast  -- plain SRT, full sentences"
Write-Host "       - LAB37 Auto     -- auto-detect language, plain SRT"
Write-Host "       - LAB37 Custom   -- settings dialog (language, style, line length)"
Write-Host "       - LAB37 Check    -- pre-flight check (run after install/Resolve update)"
Write-Host "       - LAB37 Update   -- get the latest version (one click)"
Write-Host "    4. Captions are placed on a subtitle track automatically"
Write-Host "    5. If auto-place was skipped, the SRT is in the Media Pool:"
Write-Host "       right-click it > Insert Selected Subtitles to Timeline"
Write-Host ""
Write-Host "  Captions are saved to: $captionsDir"
Write-Host "  Live progress log:      $env:TEMP\resolve_whisper.log"
Write-Host ""
Write-Host "  LAB37 TOOLS // lab37.io"
Write-Host ""
exit 0
