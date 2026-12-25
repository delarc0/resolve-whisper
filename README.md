# LAB37 TOOLS: Resolve Whisper

[![tests](https://github.com/delarc0/resolve-whisper/actions/workflows/tests.yml/badge.svg)](https://github.com/delarc0/resolve-whisper/actions/workflows/tests.yml)
[![license](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Generate editable subtitles in **DaVinci Resolve Studio** on Apple Silicon
or Windows. Choose a preset in Workspace > Scripts to caption the marked
range. You also get an SRT file. Audio stays on your computer.

**Swedish** uses [KB-Whisper](https://huggingface.co/KBLab/kb-whisper-large)
with Reels and Podcast. **Auto** detects the language using Whisper large-v3.
On [100 recordings of people reading Swedish aloud](benchmarks/README.md),
the Mac version made **25 word errors with KB-Whisper** and **101 with
large-v3** across 1,030 reference words. [Run the comparison](benchmarks/README.md#run-it-on-apple-silicon).

### One recording, two presets

| [Podcast SRT](examples/podcast.srt) | [Reels SRT](examples/reels.srt) |
| --- | --- |
| SKA DU MED PÅ MIDDAG IKVÄLL<br>ELLER HAR DU ANDRA PLANER? | SKA DU MED<br>PÅ MIDDAG IKVÄLL<br>ELLER HAR DU<br>ANDRA<br>PLANER |

[Download the 6.48-second recording](examples/swedish.flac?raw=true)
from [Klang Dialects](https://huggingface.co/datasets/KlangAI/klang-dialects)
by Klang, 2026 ([CC BY 4.0](https://creativecommons.org/licenses/by/4.0/)).
You can [try it without opening Resolve](#try-a-file-without-resolve).

## Install

Keep the cloned folder in place. Resolve runs the scripts from there.
For help from an AI assistant, see the [assisted install guide](AGENT_INSTALL.md).

### Mac (Apple Silicon)

Run these commands in Terminal with Git and [Homebrew](https://brew.sh/) installed.

```sh
brew install python@3.12 python-tk@3.12 ffmpeg
git clone https://github.com/delarc0/resolve-whisper.git
cd resolve-whisper
PATH="$(brew --prefix python@3.12)/libexec/bin:$PATH" ./setup.sh
```

Setup prepares the configured model, Swedish by default. The first use of
Auto or another language downloads a second model. Allow about 3 GB per
model plus dependencies.

### Windows (10/11)

Install Git and [Python 3.12](https://www.python.org/downloads/windows/)
with **Add python.exe to PATH** selected. Run these commands in PowerShell.

```powershell
git clone https://github.com/delarc0/resolve-whisper.git
cd resolve-whisper
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

Windows setup prepares both models by default (about 6 GB total). It
installs CUDA PyTorch when it detects an NVIDIA GPU. The Windows backend
also runs on CPU.

### Connect Resolve Studio

In **Preferences > System > General**, set **External scripting using** to
**Local**. Save and restart Resolve. Open a project and timeline, then run
**Workspace > Scripts > LAB37 Check**.

### Try a file without Resolve

After setup, run the command for your platform in the repository folder.
It creates `swedish.srt` next to the example audio.

```sh
# Mac
.venv/bin/python caption.py --file examples/swedish.flac --language sv
```

```powershell
# Windows
.\.venv\Scripts\python.exe caption.py --file examples/swedish.flac --language sv
```

## Use

1. Open **DaVinci Resolve Studio** and select a timeline
2. Set your **in and out points** (I and O keys) for the section you want captioned
3. Go to **Workspace > Scripts** and pick a preset (on some Resolve
   versions they sit under an **Edit** submenu):
   - **LAB37 Reels** - single-line Swedish captions, 1-3 words, no punctuation (9:16 reels)
   - **LAB37 Podcast** - plain Swedish SRT, full sentences
   - **LAB37 Auto** - auto-detect language, plain SRT
   - **LAB37 Custom** - opens a settings dialog first: pick language,
     caption style (full sentences or 1-5 words at a time), line length,
     ALL CAPS, and punctuation. Choices are remembered, so after dialing it
     in once for your content it's Enter-and-go.
   - **LAB37 Check** - health check, run after install or a Resolve update
4. If the timeline has no subtitle items, the tool places the captions
   automatically. It can reuse an empty subtitle track.
5. If there are already subtitles, the tool leaves those edits in place.
   Right-click the new SRT in the Media Pool and choose **Insert Selected
   Subtitles to Timeline**. If it isn't visible, use **File > Import >
   Subtitle** and select the SRT from the output folder.

![The progress window during a run](docs/progress.png)

Never drag SRT files from Finder onto the timeline - Resolve 21.0.2 has a
crash bug in its drag handler (worst on collaboration projects with locked
timelines). Auto-placement can also fail on collaboration timelines locked
by another editor; the Media Pool right-click route works once you hold the
lock.

## Caption style (font, size, stroke)

Resolve's subtitle styling has no scripting API, so the tool can't set it
for you. Style each timeline **once** and it sticks:

1. After the first generation, select the subtitle track
2. Inspector > **Track Style**: set font (e.g. Montserrat), size, stroke
3. Every caption on that track updates, and future re-generations onto the
   same track inherit the style automatically

ALL CAPS is handled by the tool itself (`"uppercase": true` in the config,
on by default) since Resolve has no caps transform.

Each Resolve run writes a new file named `<timeline> YYYYMMDD-HHMMSS.srt` so Resolve
never re-imports a stale cached version. The tool's own files older than 30
days are cleaned up automatically (set `keep_srt_days` to 0 in the config to
disable); other SRT files in the folder are never touched.

---

## Settings

After running once, a `caption_config.json` file appears in the install folder. Open it in any text editor to change:

| Setting | Default | What it does |
|---|---|---|
| `language` | `"sv"` | Transcription language. `null` = auto-detect. Note: presets pass their own language flag (Reels/Podcast force `sv`, Auto forces auto-detect), so this mainly applies to `--file` mode. |
| `min_word_probability` | `0.0` | Drop words below this Whisper confidence (0 = off). Try `0.3` on noisy footage if junk words appear. |
| `max_chars_per_line` | `42` | Characters per subtitle line |
| `max_lines` | `1` | Lines per subtitle block |
| `min_duration_s` | `1.0` | Shortest a subtitle stays on screen (seconds) |
| `max_duration_s` | `7.0` | Longest a subtitle stays on screen (seconds) |
| `max_words_per_caption` | `0` | `0` = fill lines normally. `1-5` = karaoke-style word chunks (what Reels uses) |
| `keep_srt_days` | `30` | Auto-delete this tool's old SRTs (0 = never). Only ever runs in the default `~/Desktop/Captions` folder, never in a custom `output_dir` |
| `uppercase` | `true` | ALL CAPS caption text (Resolve has no caps transform) |
| `use_kb_whisper` | `true` | Use KB-Whisper for Swedish (see below). Set `false` to force stock large-v3 |
| `initial_prompt` | `null` | Context hint for Whisper, e.g. names/jargon in the video |
| `output_dir` | `null` | Where SRTs are saved. `null` = `~/Desktop/Captions` (Resolve mode) |
| `beam_size` | `10` | Windows only; the Mac backend decodes greedily |
| `gap_frames` | `2` | Gap between consecutive subtitles, in frames |

Most people won't need to change anything. A setting with an invalid value is
ignored (with a warning in the log) rather than crashing the run.

### Swedish model selection

Choose **Svenska** in Custom, use Reels or Podcast, or pass `--language sv`.
Windows loads [KBLab's CTranslate2 weights](https://huggingface.co/KBLab/kb-whisper-large).
Apple Silicon loads a [pinned community MLX conversion](https://huggingface.co/Tibber-se/kb-whisper-large-mlx/tree/d960479e1e3f43bd8470a7856ac40808e29d1f06).
The first download requires internet access. Check the run log to see
which model loaded.

On Mac, `kb_whisper_mlx_path` can point to your own conversion. The tool
also detects an existing conversion in
`~/.cache/lab37-whisper/kb-whisper-large-mlx`. If KB-Whisper fails to load,
the tool tries stock large-v3. Set `"use_kb_whisper": false` to always use
large-v3. Auto and other languages always use large-v3.

### Where captions land

Captions are placed at the **in-point** you set, not at the top of the
timeline. If you render an in/out range, the tool shifts the subtitles to
match. If it can't determine the range with confidence, it places from the
timeline start rather than risk shifting them wrongly.

---

## Updating

```
./update.sh          # Mac
.\update.ps1         # Windows
```

Pulls the latest code and re-runs setup. Use this rather than `git pull` on
its own: the menu entries are copies that live inside Resolve's Scripts
folder, so pulling alone updates the engine and leaves the buttons stale.

Local edits are stashed, not discarded (`git stash pop` to get them back).
Restart Resolve afterwards, then run **LAB37 Check**.

To see which build you are on, run LAB37 Check, or look at the first line of
the run log: `resolve-whisper build <sha> (<date>)`. The log is
`/tmp/resolve_whisper.log` on Mac and `%TEMP%\resolve_whisper.log` on
Windows.

---

## Health check

Run this once after install and after any DaVinci Resolve update:

**From Resolve:** Workspace > Scripts > **LAB37 Check**
**Or terminal:** `./.venv/bin/python caption.py --check`

It validates the Python environment, ffmpeg, the VAD model, the Resolve
connection, and the `Audio Only` render preset (creating it if missing).
Output goes to `/tmp/resolve_whisper_check.log` when launched from Resolve.

## Troubleshooting

Run **LAB37 Check** first - it catches almost everything below automatically.

**Script doesn't appear in Workspace > Scripts**
Re-run `./setup.sh`. It copies the scripts to Resolve's scripts folder.

**"Python environment not found" error**
Re-run setup. The virtual environment may not have been created.

**Transcription takes forever**
Check the run log for a model download or CPU fallback. Speed depends on the hardware and how much speech the recording contains.

**Captions are in the wrong language**
Use the **LAB37 Auto** preset (auto-detects), or set `"language"` in `caption_config.json` for `--file` mode.

**Nothing happens when I click the script**
Make sure you have a timeline selected (not just a project open). The script needs an active timeline to work with.

**Resolve crashes when dragging the SRT into the timeline**
Known Resolve 21.0.2 bug (segfault in the drag handler, especially on cloud
collaboration projects where another machine holds timeline locks). Don't
drag from Finder. The tool imports the SRT into the Media Pool for you:
right-click it there > **Insert Selected Subtitles to Timeline**. Also make
sure no collaborator has the timeline open so you hold the lock.

**"Another caption run is in progress"**
A previous run is still working (or its progress window is open). Wait for it
or cancel it from its progress window, then try again.

**"'Audio Only' render preset not found"**
Run **LAB37 Check** - it'll create the preset for you.

**"'Audio Only' preset is misconfigured"**
The preset was edited (probably exported as video by accident). Recreate it:
`./.venv/bin/python create_audio_only_preset.py --force`

**Render starts but never completes / log shows "Render timed out"**
Check `/tmp/resolve_whisper.log`. If the render genuinely got stuck (not just slow), it usually means another job is queued and the render queue got confused. Open the Deliver page, clear stuck jobs, and run again.

**Resolve scripts menu vanished after a Resolve update**
Re-run setup so the Lua launchers get re-copied to the new Scripts folder, then run **LAB37 Check** to confirm.

---

## Advanced: command line

You can also use it outside of Resolve to caption any audio/video file:

```
.venv/bin/python caption.py --file video.mp4
.venv/bin/python caption.py --file interview.wav --language sv
.venv/bin/python caption.py --file clip.mov --language auto
```

File mode defaults to Swedish on a fresh install. The SRT appears next to the source file. Use `--output new-name.srt` to keep an existing SRT with the same name.

---

## Requirements

- DaVinci Resolve Studio 18+ for the timeline workflow. File mode runs independently.
- Python 3.10+
- Mac (Apple Silicon, mlx backend) or Windows 10/11 (faster-whisper backend;
  NVIDIA GPU used automatically via CUDA, else CPU)
- About 3 GB per model, plus Python dependencies and optional CUDA libraries

---

## Support

Issues and pull requests are welcome. Support is best-effort. See
[CONTRIBUTING.md](CONTRIBUTING.md) for what to include in a report (the
health check output and your Resolve version answer most of them) and how to
run the tests.

---

## License

MIT - see [LICENSE](LICENSE). The Whisper models and DaVinci Resolve
itself carry their own separate licenses. The example audio and transcripts
are [attributed separately](benchmarks/README.md).

Bugs and questions: https://github.com/delarc0/resolve-whisper/issues

---

LAB37 TOOLS // lab37.io
