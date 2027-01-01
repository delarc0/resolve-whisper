#!/bin/bash
set -e

echo ""
echo "  LAB37 TOOLS: Resolve Whisper (Mac)"
echo "  AI-powered captions for DaVinci Resolve"
echo "  ========================================"
echo ""

APP_DIR="$(cd "$(dirname "$0")" && pwd)"
PY="$APP_DIR/.venv/bin/python3"
python_cmd=""
if [ "$(uname -m)" != arm64 ]; then
    echo "  ERROR: Run setup on Apple Silicon from an arm64 Terminal."
    exit 1
fi
if [ "$(uname -s)" = Darwin ] && [ "$(sw_vers -productVersion | cut -d. -f1)" -lt 14 ]; then
    echo "  ERROR: Resolve Whisper requires macOS 14 or newer for current MLX and PyTorch builds."
    exit 1
fi

# Resolve opens Terminal without the PATH used during first install.
# Prefer the working environment, then try the documented Homebrew version.
for candidate in "$PY" python3.12 /opt/homebrew/bin/python3.12 python3 python3.14 python3.13 python3.11; do
    if "$candidate" -c 'import sys; sys.exit(not (3, 11) <= sys.version_info < (3, 15))' 2>/dev/null; then
        python_cmd="$candidate"
        break
    fi
done
if [ -z "$python_cmd" ]; then
    echo "  ERROR: Python 3.11 to 3.14 required. Install with brew install python@3.12"
    exit 1
fi
PY_VER=$("$python_cmd" -c 'import sys; print("%d.%d" % sys.version_info[:2])')
echo "  Python $PY_VER OK"

# --- ffmpeg (mlx-whisper needs it for non-WAV decoding) ---
if ! command -v ffmpeg &>/dev/null; then
    echo "  WARN: ffmpeg not in PATH. Installing via brew..."
    if ! command -v brew &>/dev/null; then
        echo "  ERROR: brew not found. Install ffmpeg manually: brew install ffmpeg"
        exit 1
    fi
    brew install ffmpeg
fi
echo "  ffmpeg OK"

# --- Tk bindings (needed for the floating progress window) ---
# Homebrew Python doesn't bundle tk; without this the UI silently falls back
# to log-only mode. Detect first to avoid an unnecessary brew install.
if ! "$python_cmd" -c "import tkinter" 2>/dev/null; then
    PY_MM="$PY_VER"
    if command -v brew &>/dev/null; then
        echo "  WARN: tkinter missing. Installing python-tk@$PY_MM..."
        brew install "python-tk@$PY_MM" || \
            echo "  WARN: python-tk@$PY_MM install failed; UI will be log-only."
    else
        echo "  WARN: tkinter missing and brew unavailable; UI will be log-only."
    fi
fi
"$python_cmd" -c "import tkinter" 2>/dev/null && echo "  tkinter OK" || echo "  tkinter NOT available (UI will fall back to log-only)"

echo "  [1/4] Checking virtual environment..."
if [ "$python_cmd" != "$PY" ]; then
    if [ -e "$APP_DIR/.venv" ]; then
        # A stale venv may contain other tools. Preserve it for recovery.
        backup="$APP_DIR/.venv.previous.$(date +%Y%m%d%H%M%S)"
        mv "$APP_DIR/.venv" "$backup"
        echo "         Previous environment saved at $backup"
    fi
    "$python_cmd" -m venv "$APP_DIR/.venv"
fi

echo "  [2/4] Updating dependencies and testing speech detection..."
"$PY" -m pip install --quiet --upgrade pip
"$PY" -m pip install --quiet --upgrade --upgrade-strategy eager -r "$APP_DIR/requirements-mac.txt"
"$PY" -m pip check
(cd "$APP_DIR" && "$PY" -c 'from check import check_backend; check_backend()')

# --- Resolve Scripts folder ---
# Mac Resolve 20 has a known bug where scripts in Utility/ don't appear in
# Workspace > Scripts. Page-specific subfolders (Edit/Comp/Color/Deliver) DO
# work, so we install to Edit/ since captions are an Edit-page task.
# Mac Resolve also doesn't list .py files in the menu, only .lua -- so a
# Lua launcher shells out to caption.py.
RESOLVE_SCRIPTS="$HOME/Library/Application Support/Blackmagic Design/DaVinci Resolve/Fusion/Scripts/Edit"

echo "  [3/4] Installing Lua launchers to Resolve..."
mkdir -p "$RESOLVE_SCRIPTS" "$HOME/Library/Logs"
# Clean up legacy installs:
# - _launcher.lua: old shared launcher, junk menu entry (presets are
#   self-contained now)
# - Utility/LAB37 Resolve Whisper.py: the original in-process stub. It runs
#   Tkinter dialogs INSIDE Resolve via fuscript, which freezes Resolve on
#   macOS. Hidden on Resolve 20 (Utility menu bug) but Resolve 21 shows it
#   again, so it must go or users click the wrong entry.
rm -f "$RESOLVE_SCRIPTS/_launcher.lua"
rm -f "$HOME/Library/Application Support/Blackmagic Design/DaVinci Resolve/Fusion/Scripts/Utility/LAB37 Resolve Whisper.py"
# Preset menu entries: one per common workflow
cp "$APP_DIR/presets/LAB37 Reels.lua"   "$RESOLVE_SCRIPTS/"
cp "$APP_DIR/presets/LAB37 Podcast.lua" "$RESOLVE_SCRIPTS/"
cp "$APP_DIR/presets/LAB37 Auto.lua"    "$RESOLVE_SCRIPTS/"
cp "$APP_DIR/presets/LAB37 Custom.lua"  "$RESOLVE_SCRIPTS/"
cp "$APP_DIR/presets/LAB37 Check.lua"   "$RESOLVE_SCRIPTS/"
cp "$APP_DIR/presets/LAB37 Update.lua"  "$RESOLVE_SCRIPTS/"
echo "$APP_DIR" > "$RESOLVE_SCRIPTS/resolve_whisper_path.txt"

# Pre-create the captions output dir referenced in the post-install message
mkdir -p "$HOME/Desktop/Captions"

echo "  [4/4] Preparing the configured model (~3 GB, plus 356 MB for Swedish timing)..."
# Use the runtime selection, including local conversions and the stock
# fallback. The other model downloads only if a preset needs it.
if (cd "$APP_DIR" && .venv/bin/python3 -c 'from transcribe import Transcriber; print("         Model ready:", Transcriber().model_name)'); then
    echo "         Selecting another language may download a second model (~3 GB)."
else
    echo "  WARN: Model preparation failed. Check the error above. First use will retry."
fi

(cd "$APP_DIR" && .venv/bin/python3 -c 'import config
if config.cfg["align_swedish"] and config.cfg["language"] == "sv":
    from alignment import prepare_model
    prepare_model()') || echo "  WARN: Swedish timing model unavailable. First use will retry."

BUILD="$("$APP_DIR/.venv/bin/python3" "$APP_DIR/version.py" 2>/dev/null || echo unknown)"

echo ""
echo "  ========================================"
echo "   SETUP COMPLETE  (build $BUILD)"
echo "  ========================================"
echo ""
echo "  How to use:"
echo "    1. Open DaVinci Resolve Studio"
echo "    2. Select a timeline, set in/out points (I and O)"
echo "    3. Workspace > Scripts > LAB37 (pick a preset)"
echo "       (on some Resolve versions they sit under an Edit submenu)"
echo "       - LAB37 Reels    -- single-line SRT, 1-3 words, no punctuation"
echo "       - LAB37 Podcast  -- plain SRT, full sentences"
echo "       - LAB37 Auto     -- auto-detect language, plain SRT"
echo "       - LAB37 Custom   -- settings dialog (language, style, line length)"
echo "       - LAB37 Check    -- pre-flight check (run after install/Resolve update)"
echo "       - LAB37 Update   -- get the latest version (one click)"
echo "    4. Captions are placed on a subtitle track automatically"
echo "    5. If auto-place was skipped, the SRT is in the Media Pool:"
echo "       right-click it > Insert Selected Subtitles to Timeline"
echo "       (never drag an .srt from Finder into Resolve -- it crashes Resolve 21)"
echo ""
echo "  Captions are saved to: ~/Desktop/Captions/"
echo "  Live progress log:      ~/Library/Logs/resolve_whisper.log"
echo "  To update later:        ./update.sh"
echo ""
echo "  LAB37 TOOLS // lab37.io"
echo ""
