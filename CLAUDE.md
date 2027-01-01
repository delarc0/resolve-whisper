# resolve-whisper

Local AI captions for DaVinci Resolve Studio (a LAB37 tool). Renders timeline
audio via the render queue, transcribes locally with Whisper (mlx-whisper on
Apple Silicon, faster-whisper on Windows), writes an SRT, and imports it into
Resolve's Media Pool.

Cross-platform (Mac + Windows), one codebase. All OS differences route
through `platforminfo.py`; the Mac and Windows transcription backends split
at a single branch in `transcribe.py` and share no fragile code, so a change
to one platform can't destabilize the other. Mac is the primary/most-tested
platform.

## Installing this for a user?

Follow **AGENT_INSTALL.md** - a step-by-step runbook written for AI agents
assisting non-technical users. Human-facing instructions live in README.md.

## Architecture (Mac is the primary platform)

- `presets/*.lua` - Resolve menu entries (Workspace > Scripts); thin: each
  holds tool/args, reads the pointer file for the install dir, then dofile()s
  the shared launcher and CALLS the function it returns
- `preset_launch.lua` - the one cross-platform launcher (lives in the app
  dir, NOT Scripts/Edit, so it isn't its own menu entry). Returns a FUNCTION;
  see the globals invariant below. Runs caption.py
  detached with the preset's args; no env exports (caption.py bootstraps the
  Resolve module path itself), so no fragile per-OS shell quoting
- `platforminfo.py` - single OS boundary: flags, Resolve scripts/API/lib
  paths, ffmpeg/ffprobe finder, and `bootstrap_resolve_env()` which sets
  RESOLVE_SCRIPT_* and adds the Modules dir to sys.path
- `caption.py` - the pipeline and its plumbing: the run lock, the status
  file, the progress-window subprocess, and the two run modes
  (`run_resolve_mode`: render timeline audio → transcribe → SRT →
  auto-import to Media Pool; `run_file_mode`: `--file`, standalone, no
  Resolve). They share `_apply_cli_overrides`, `_transcribe_to_srt` and
  `_ensure_terminal_status`, so the preset flags, the Whisper failure paths
  and the progress window behave identically in both. `--dialog` spawns the
  Custom settings window
- `resolve_api.py` - everything that talks to Resolve, kept apart so the
  Resolve-shaped code (the 18-to-21 compat shims, the borrowed Deliver page
  and its restore paths) can be read on its own. Owns no UI: `render_audio`
  takes an `on_status` callback and the caller decides what that means, so
  nothing in here touches the status file
- `check.py` - the pre-flight health check (`caption.py --check`). Reports
  every step PASS or FAIL with the remedy, writes its own log for install
  agents to read, and creates the "Audio Only" preset if it is missing. It
  borrows the Deliver page under the same restore rules as the render path
- `transcribe.py` - Whisper wrapper. Backend splits at ONE branch: mlx +
  silero-vad (Mac) vs faster-whisper with its own VAD (Windows/other).
  The Windows backend passes separate speech ranges on the original clock.
  Concatenating across pauses can drop a repeated take entirely.
- `alignment.py` - explicit Swedish only. Both backends pass original mono
  audio to a pinned local VoxRex ONNX model after recognition. Match letters
  with CTC in bounded windows. Keep the text and use Whisper times if the
  timing pass fails. Commit changes only after every window succeeds.
  The timing model is a SHA-256 pinned GitHub release asset. Keep the
  release and filename stable. An offline upgrade can use a verified
  earlier model from the local Hugging Face cache.
- `srt.py` - both presets partition speech at sentence and silence boundaries.
  Podcast balances line lengths. Reels prefers held words on their own when
  that leaves enough time to read the adjacent captions.
- `progress_ui.py` - Tk progress window; talks to caption.py via an atomic
  JSON status file; Cancel delivers SIGTERM on Mac or a per-run request file on Windows
- `settings_ui.py` - settings dialog for the Custom preset (caption.py
  --dialog spawns it); persists last-used choices to custom_settings.json,
  returns them via a SETTINGS: JSON line on stdout
- `ui_theme.py` - shared Tk theme: a charcoal token set plus
  Aqua-safe widgets (macOS ignores colors on native tk.Button/OptionMenu,
  so buttons/selects/toggles are Label/Frame-based). Verify UI changes with
  screenshots; Aqua renders wrong silently
- `config.py` - defaults, `caption_config.json` generation, per-key type
  validation (a bad value used to crash AFTER the render), and
  `model_for_language()`: explicit Swedish uses KB-Whisper. On Mac an
  existing local conversion takes priority over the pinned MLX snapshot.
  Auto and other languages stay on multilingual large-v3.

Cross-platform via one codebase (see the isolation note up top). Windows
install is `setup.ps1`; Mac is `setup.sh`. The OLD Windows path
(resolve_script.py + launcher_stub.py + setup.bat) was removed 2026-07-15
because it ran Tk dialogs INSIDE Resolve's process (froze Resolve) and had
drifted from the hardened pipeline. Don't resurrect that in-process design;
the current Windows support reuses the same detached-subprocess pipeline as
Mac, which is why it can't drift. On Windows the main thread handles a cancel request at the next progress
update so that the render queue and Deliver settings can be restored.

Caption placement: SRT is imported to the Media Pool and placed on a fresh
subtitle track via `AppendToTimeline` - which returns None even on success
(verify by counting track items) and fails when another collaborator holds
the timeline lock. Subtitle track STYLE (font/size/stroke) has no scripting
API at all; users style the track once per timeline in the Inspector. ALL
CAPS therefore lives in the text (`uppercase` config).

## Invariants worth not breaking

These were each a real bug found in the 2026-07 audit; the comments at each
site explain why. Summary so they aren't "simplified" away:

- **The run lock is a kernel lock** (flock/msvcrt) on a held-open fd, not a
  file's existence. That is what survives SIGKILL. Do not go back to
  PID-liveness probing: `os.kill(pid, 0)` TERMINATES on Windows.
- **The status file is per-run** (`...status.<pid>.json`). A shared path let
  a lingering window adopt the next run's pid and cancel it.
- **Caption placement offset**: `SelectAllFrames` wins over MarkIn, and a
  duration cross-check guards the rest. Shifting captions wrongly is worse
  than not shifting them, so anything ambiguous returns 0.
- **Never fuse or drop caption text**: punctuation removal replaces with a
  space (not nothing) and protects decimals - "3,5 miljoner" must not become
  "35 miljoner". Line overflow is never truncated; losing a word is worse
  than an extra line.
- **Mac timing**: both large-v3 models need their published alignment
  heads applied to the MLX model cache. The default head selection loses
  speech in long windows. Slice each speech range separately and restore
  its sample offset. mlx-whisper 0.4.3 ignores later clip starts in a list.
- **Timing is normalised at the WORD level** before chunking, and the
  zero-duration guard compares MILLISECONDS (the SRT's resolution).
- **SRT cleanup only sweeps the tool's own default folder**, and logs every
  filename it deletes.
- **Lua globals do not cross `dofile()`** in Resolve's sandbox. The launcher
  takes `(TOOL, ARGS, app_dir)` as ARGUMENTS and each preset calls the
  returned function. Setting `LAB37_*` globals looks right, passes review,
  and makes every menu entry a silent no-op: the launcher sees nil for all
  of them. Verified under `fuscript -l lua`; tests/test_preset_launch.py
  pins it.
- **Auto-place is gated on subtitle ITEMS, not tracks.** Resolve leaves an
  empty `Subtitle 1` behind for anyone who has touched subtitles once, and
  gating on track count sent those users to a Media Pool fallback that does
  not reliably work on Resolve 21.0.4 (imported SRTs are not always
  enumerable in the pool).
- **The Deliver page is borrowed, not owned.** Rendering mutates the render
  preset, format/codec, output path, the queue, and the page the user is
  looking at. Restore settings that the API reports in a `finally`, on the
  failure paths too. Resolve can omit quality and custom names - Resolve parks users on Deliver during AddRenderJob,
  and an early return used to leave them there. Only jobs we added are ever
  deleted.

## Development

- Tests: `./.venv/bin/python -W error::ResourceWarning -m unittest discover
  -s tests` - pure logic, no Resolve required. Run after any change. The
  `-W` flag is what CI runs: a leaked handle or subprocess pipe is invisible
  in a passing run and is what exhausts handles on a long session. A few
  tests additionally drive Resolve's own `fuscript` when it is installed,
  and skip when it isn't.
- Lint: `uvx flake8 --select=F *.py tests/*.py` - F rules only (undefined
  names, dead imports). Same gate as CI. No formatter, deliberately: the
  workarounds in here only make sense next to the comments explaining them.
- Before a Mac install or upgrade, check `sw_vers -productVersion`. On macOS 13
  or earlier, leave the checkout and environment untouched. Older updaters
  can change the checkout before setup checks the OS.
- Updating an install is `./update.sh` / `.\update.ps1` (pull + setup).
  Never tell a user to `git pull` alone: the presets are copies inside
  Resolve's Scripts folder and would stay stale.
- `version.py` stamps a build id into every run log and the health check, so
  a bug report from another machine says which code produced it.
- Live verification needs Resolve Studio running: `caption.py --check`
  (or Workspace > Scripts > LAB37 Check; some Resolve versions put
  the entries under an Edit submenu instead).
- Resolve API version gotchas (21.x job-key renames, the factory Audio Only
  preset, the SRT drag-crash bug) are handled by compat shims and documented
  inline where they live. Don't remove them; Resolve 18-21 must all work.
- Never make captions import via Finder drag - Resolve 21.0.2 segfaults in
  its drag handler. The Media Pool route is deliberate.
