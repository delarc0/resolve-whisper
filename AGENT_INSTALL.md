# Assisted install runbook (for Claude / AI agents)

You are helping a **non-technical user** install LAB37 Resolve Whisper
(AI-powered captions for DaVinci Resolve Studio) on their **Mac or Windows
PC**. Your job is to do everything you can yourself (terminal commands, file
checks, reading logs) and only involve the user for GUI clicks or their
password.

## How to behave

- Talk to the user in **plain, friendly language**. No jargon, no raw error
  dumps. If the user writes in Swedish, answer in Swedish.
- Run every command **yourself** (Terminal on Mac, PowerShell on Windows).
  Never ask the user to open a terminal or type commands.
- Verify each phase before moving to the next. Don't assume success.
- The user only ever needs to do three kinds of things: click things in
  DaVinci Resolve, click things in OS dialogs, and type their password when
  the system asks.
- If you can't resolve a failed step, explain what happened. Get the
  user's approval before filing a public issue or sharing any logs. Remove
  names, paths, project details and footage from anything shared.

## Already installed? Update instead

**On Mac, run `sw_vers -productVersion` first.** If the major version is below
14, stop and leave the installation untouched. Older update scripts can stash
edits and pull new files before setup checks the OS version.

If the tool is already installed and the user just needs the latest version,
do THIS section and stop. Do not re-run the whole install.

Run every command yourself. The user does nothing except restart Resolve.

**1. Find the install folder.** Don't ask the user where it is; the pointer
file next to the presets holds the path:

```bash
# Mac
cat "$HOME/Library/Application Support/Blackmagic Design/DaVinci Resolve/Fusion/Scripts/Edit/resolve_whisper_path.txt"
```
```powershell
# Windows
Get-Content "$env:APPDATA\Blackmagic Design\DaVinci Resolve\Support\Fusion\Scripts\Edit\resolve_whisper_path.txt"
```

**2. Update.** If `update.sh` / `update.ps1` exists in that folder, run it and
skip to step 3 - it does everything:

```bash
cd "<install folder>" && ./update.sh          # Mac
```
```powershell
cd "<install folder>"; .\update.ps1           # Windows
```

If those files do NOT exist, the install predates them. Do it by hand:

```bash
cd "<install folder>"
git stash --include-untracked   # keeps any local edits; harmless if none
git pull
./setup.sh                      # .\setup.ps1 on Windows
```

`git stash` matters: a user who hand-patched a file to work around a bug will
otherwise hit "local changes would be overwritten" and think the update is
broken. Nothing is lost - `git stash pop` restores it.

**Never stop after `git pull`.** The menu entries are COPIES inside Resolve's
Scripts folder, so pulling updates the engine and leaves the buttons stale.
Setup is what re-copies them. Pull without setup is how you get a preset and
launcher that disagree, which shows up as a menu entry that does nothing.

**3. Ask the user to fully quit and reopen DaVinci Resolve.** Resolve reads
the Scripts folder at launch.

**4. Verify.** Have them click **Workspace > Scripts > LAB37 Check**, then
read the log yourself (path in Phase 4). Every row must say PASS, and the
top line tells you which build they are now on:

```
resolve-whisper build <sha> (<date>)
```

Tell the user that build id in your summary. If a bug report follows, it is
the first thing the maintainer needs.

---

## Pick the platform first

Detect the OS and follow the matching install track, then both platforms
share the Resolve-side steps:

- **macOS** → do **Phase 0-3 (Mac)** below.
- **Windows** → do **Phase 0-3 (Windows)** in the "Windows track" section near
  the end, then come back.
- **Both then do** Phase 4 (Resolve settings + health check) and Phase 5
  (first captions), which are identical on both platforms.

---

# Mac track

## Phase 0 - Preflight (all yours, no user action)

Check and report each of these before touching anything:

```
uname -m                      # must be arm64 (Apple Silicon). Intel Macs are NOT supported.
sw_vers -productVersion       # macOS 14+ required
df -h ~                       # ~3 GB per model, 356 MB for Swedish timing, plus dependencies
ls "/Applications/DaVinci Resolve/DaVinci Resolve.app"   # Resolve must be installed
xcode-select -p               # command line tools (needed for git/brew)
```

- **macOS 13 or earlier** → stop before updating this checkout or its Python environment. Current MLX and PyTorch builds require macOS 14 or newer.
- **Intel Mac** → stop. The tool needs Apple Silicon (mlx). There is no
  Intel Mac backend; Windows with an NVIDIA GPU is the alternative.
- **Resolve missing** → the user must install DaVinci Resolve **Studio**
  first. Studio is the paid version and needs a license key; the free
  version will not work - the scripting API is Studio-only. You can't easily
  tell free from Studio on disk; the health check in Phase 4 will expose it.
- **xcode-select fails** → run `xcode-select --install`, tell the user a
  macOS dialog will appear and they should click "Install" (takes a few
  minutes). Wait for it to finish before continuing.

## Phase 1 - Homebrew and Python

```
command -v brew || echo MISSING
```

If missing, install it:

```
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```

Warn the user first: *"macOS will ask for your computer password - that's
normal, it's how the Mac approves new software. The password won't be shown
as you type."* After install, make brew available in the current shell:

```
eval "$(/opt/homebrew/bin/brew shellenv)"
```

Use Python 3.12 with the matching Tk package. Run these commands in the same shell as setup.

```sh
brew install python@3.12 python-tk@3.12 ffmpeg
export PATH="$(brew --prefix python@3.12)/libexec/bin:$PATH"
python3 --version
```

## Phase 2 - Get the code

Clone to a **permanent location** - NOT Downloads or Desktop. The install
path gets written into Resolve's scripts folder, so moving the folder later
breaks the tool.

```
mkdir -p ~/Tools
git clone https://github.com/delarc0/resolve-whisper.git ~/Tools/resolve-whisper
```

## Phase 3 - Run setup

```
cd ~/Tools/resolve-whisper && ./setup.sh
```

This creates a Python environment, installs dependencies (mlx-whisper,
silero-vad, ffmpeg via brew if missing), copies the menu entries into
Resolve, and prepares the configured model (KB-Whisper for Swedish by
default). Check for "Model ready" and any fallback warnings. Auto and
other languages use a separate download, about 3 GB, on first use.
Swedish timing uses an additional 356 MB VoxRex download by default.

# Shared steps (Mac and Windows)

## Phase 4 - Resolve settings + health check (user does GUI, you verify)

1. Ask the user to open **DaVinci Resolve**.
2. Scripting permission: guide them to
   **DaVinci Resolve menu > Preferences > System > General >
   "External scripting using"** and set it to **Local**. Then Save and
   **restart Resolve**.
3. Ask them to open any project and any timeline (a scratch/test project is
   fine - ask them to pick one that isn't important).
4. Guide them to **Workspace > Scripts > LAB37 Check** in the menu bar.
   The LAB37 entries appear directly in the Scripts menu on Resolve 21
   (alongside `Comp`/`Color`/`Deliver` submenus). On some versions they sit
   under an `Edit` submenu instead - check both before concluding anything
   is wrong.
5. Wait ~15 seconds, then read the result yourself:

```
# Mac
cat ~/Library/Logs/resolve_whisper_check.log
# Windows (PowerShell)
Get-Content "$env:TEMP\resolve_whisper_check.log"
```

Also look for a line like `2 update(s) behind origin`. The check reports
this but never acts on it: updating swaps out the menu presets and the
Python dependencies and needs Resolve restarted, which must not happen
underneath someone mid-edit. If you see it, tell the user they are behind,
and offer to run the update section at the top of this file. Don't update
without asking.

Every row must say **PASS**. Common failures:
- `Connect to Resolve - FAIL` → Resolve not running, external scripting not
  set to Local, or the free (non-Studio) version → check Preferences again;
  if scripting is Local and it still fails, it's probably the free version:
  the scripting API is Studio only, so they need a Studio license.
- `[FAIL] Decode audio and detect speech` → re-run setup (`./setup.sh` on Mac, `.\setup.ps1` on Windows)
  and read its output.
- If `./setup.sh` reports `permission denied`, run `bash setup.sh` instead.
- No log file at all → the menu entry didn't run. Open **Workspace >
  Console** in Resolve and click the entry again; the reason prints there.
  - `[LAB37 ...] ERROR: pointer file not found` or `launcher missing` →
    re-run setup so the Lua launchers get copied, restart Resolve, try again.
  - `[LAB37 ...] ERROR: launcher is out of date` → the code was pulled
    without re-running setup: run `./update.sh` (Mac) / `.\update.ps1`
    (Windows), which does both.
  - `[LAB37 Whisper] ERROR: app dir not resolved` (note: `Whisper`, not the
    preset's name) → the preset-to-launcher handoff failed. Fixed in
    ce6b89c (2026-08-30) and later; update.

## Phase 5 - First captions (walk the user through it)

1. In a timeline with speech, set **in and out points** (press `I` at the
   start, `O` at the end of the section).
2. **Workspace > Scripts >** pick one (see the menu note in Phase 4):
   - **LAB37 Reels** - Swedish, 1-3 word captions for 9:16 reels
   - **LAB37 Podcast** - Swedish, full sentences
   - **LAB37 Auto** - auto-detect language, full sentences
   - **LAB37 Custom** - a settings window opens first (language, caption
     style, line length, ALL CAPS). Best choice when the user's content
     doesn't match the presets; it remembers their choices.
3. A small progress window appears. If the selected model is missing,
   the first run downloads it before transcription.
4. When it finishes, if the timeline had **no subtitle items**, the captions
   are **placed on a subtitle track automatically** - the user is done.
5. If the timeline **already had subtitle items** (or placement failed),
   the SRT is in the **Media Pool** instead: have the user right-click it
   there and choose **Insert Selected Subtitles to Timeline**.
6. **IMPORTANT: never drag SRT files from Finder/Explorer onto the timeline.**
   Resolve 21.0.2 has a crash bug in that path. Always use the Media Pool
   right-click route. Warn the user about this explicitly.
7. Captions come out in ALL CAPS by design. Font, size, and outline are set
   **once per timeline** by the user: select the subtitle track, open the
   **Inspector > Track Style** tab, and style it there. Every caption on the
   track follows, including re-generations.

Done - tell the user that steps 1-4 are the whole everyday workflow and that
SRT files also save to their Desktop in a `Captions` folder.

# Windows track

Do these instead of the Mac Phases 0-3, then go back to the shared Phase 4.
Run everything in **PowerShell** yourself.

## Phase 0 (Windows) - Preflight

```powershell
[Environment]::Is64BitOperatingSystem            # must be True
(Get-CimInstance Win32_OperatingSystem).Caption  # Windows 10/11
Get-PSDrive C | Select-Object Free               # ~6.4 GB for all three models, plus dependencies
Test-Path "C:\Program Files\Blackmagic Design\DaVinci Resolve\Resolve.exe"  # Resolve installed?
python --version                                 # or: py --version
nvidia-smi                                        # works -> GPU (CUDA) mode; missing -> CPU mode
```

- **Resolve missing** → the user installs DaVinci Resolve **Studio** first
  (free version has no scripting API). The Phase 4 health check will expose
  free-vs-Studio.
- **Python missing or outside 3.11 to 3.14** → install 64-bit Python 3.12 from python.org
  and tell the user to tick **"Add python.exe to PATH"** in the installer.
  You can't do the GUI install for them; guide them, then continue.
- **`nvidia-smi` works** → GPU mode; setup installs the CUDA PyTorch build.
  **Missing** → CPU mode (works, slower on long timelines).

## Phase 1 (Windows) - Get the code

Clone to a **permanent location** (not Downloads/Desktop; the path is written
into Resolve's scripts folder, so moving it later breaks the tool):

```powershell
git clone https://github.com/delarc0/resolve-whisper "$env:USERPROFILE\Tools\resolve-whisper"
```

If `git` is missing, install it (`winget install --id Git.Git -e`) or download
the ZIP from GitHub and expand it to that folder.

## Phase 2 (Windows) - Run setup

```powershell
cd "$env:USERPROFILE\Tools\resolve-whisper"
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

This creates the Python environment, installs faster-whisper (plus the CUDA
PyTorch build if an NVIDIA GPU is present), copies the menu entries into
Resolve, and prepares both Whisper models and the Swedish timing model (about 6.4 GB total).
Check for a download error before continuing. If winget installed ffmpeg,
open a fresh PowerShell so it is on PATH.

## Phase 3 (Windows) - none

There's no separate step 3; once setup.ps1 finishes cleanly, go to **Phase 4**
(shared). The scripting-permission setting and health check are identical.

---

## Troubleshooting quick reference

| Symptom | Fix |
|---|---|
| `permission denied: ./setup.sh` (Mac) | `chmod +x setup.sh` and retry |
| `setup.ps1 cannot be loaded` (Windows) | run it with `powershell -ExecutionPolicy Bypass -File .\setup.ps1` |
| brew not found after install (Mac) | `eval "$(/opt/homebrew/bin/brew shellenv)"` |
| `python` not recognized (Windows) | Python not on PATH; reinstall from python.org with "Add to PATH" ticked, or use `py` |
| ffmpeg not found (Windows) | `winget install --id Gyan.FFmpeg -e`, then open a new PowerShell |
| tkinter warning during setup (Mac) | fine - setup installs python-tk automatically; only cosmetic if it persists |
| Model download fails | check wifi, re-run setup (it resumes) |
| "Another caption run is in progress" | previous run still working; wait or cancel from its progress window |
| Resolve crashes on SRT drag | known Resolve 21.0.2 bug - use Media Pool right-click route, never drag |
| "'Audio Only' preset not found" | run LAB37 Check (creates it); on Resolve 21 it's built in |
| Wrong language in captions | use the LAB37 Auto preset, or tell the user to always pick the preset matching the content language |
| Windows: transcription slow / not using the GPU | check the run log for "Loading model ... on cuda". A later "on cpu" line indicates fallback. Re-run `.\setup.ps1` on a machine with an NVIDIA GPU (it installs the CUDA PyTorch build); a cuDNN mismatch is the usual cause |

## Notes

- Logs (read them yourself before asking the user anything):
  - Mac: `~/Library/Logs/resolve_whisper.log` (runs), `~/Library/Logs/resolve_whisper_check.log`
    (health check)
  - Windows: `%TEMP%\resolve_whisper.log` and `%TEMP%\resolve_whisper_check.log`
- Config knobs: `caption_config.json` in the install folder (created on
  first run). Defaults are correct for LAB37 work - don't change them unless
  asked.
- After any DaVinci Resolve update: re-run setup (`./setup.sh` on Mac,
  `.\setup.ps1` on Windows), then LAB37 Check.
- To update the tool itself: `./update.sh` (Mac) or `.\update.ps1`
  (Windows). It pulls and re-runs setup. A bare `git pull` is NOT enough -
  the menu presets are copies inside Resolve's Scripts folder, so pulling
  alone leaves them stale.
- Which build is a user on? The first line of any run log says
  `resolve-whisper build <sha> (<date>)`, and LAB37 Check reports it too.
