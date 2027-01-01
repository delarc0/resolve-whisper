# Resolve Whisper

Generate editable subtitles and an SRT file from a marked range in **DaVinci Resolve Studio**. Reels and Podcast use KB-Whisper for Swedish. Audio stays on your Mac or Windows PC.

[**Play the demo with sound**](https://delarc0.github.io/resolve-whisper/) · [På svenska](README.sv.md) · [Install on Mac](#mac-apple-silicon) · [Install on Windows](#windows-1011) · [Update](#updating)

<a href="https://delarc0.github.io/resolve-whisper/">
<picture>
  <source media="(max-width: 680px) and (prefers-reduced-motion: reduce)" srcset="https://raw.githubusercontent.com/delarc0/resolve-whisper/main/docs/timeline-mobile.png">
  <source media="(prefers-reduced-motion: reduce)" srcset="https://raw.githubusercontent.com/delarc0/resolve-whisper/main/docs/timeline.png">
  <source media="(max-width: 680px)" srcset="https://raw.githubusercontent.com/delarc0/resolve-whisper/main/docs/timeline-mobile.gif">
  <img src="docs/timeline.gif" width="100%" alt="A Stockholm ferry at sunset. The same Swedish question appears in two long captions with Podcast and four short ones with Reels.">
</picture>
</a>

The same Swedish dinner invitation takes [two captions in Podcast](examples/podcast.srt) and [four in Reels](examples/reels.srt). The animation uses the subtitle timings and waveform from [this 6.48-second recording](examples/swedish.flac?raw=true) by [Klang](https://huggingface.co/datasets/KlangAI/klang-dialects) ([CC BY 4.0](https://creativecommons.org/licenses/by/4.0/)).

[Switch to Reels](https://delarc0.github.io/resolve-whisper/?preset=reels) · [Download the 10-second MP4](https://delarc0.github.io/resolve-whisper/resolve-whisper.mp4) · [Try your own file without Resolve](#try-a-file-without-resolve)

## Resolve Studio and Resolve Whisper side by side

[**Watch the 12-second comparison**](https://delarc0.github.io/resolve-whisper/compare.mp4) · [Get the audio and both SRT files](examples/comparison/)

Both tracks bring in the second speaker at 5.00 seconds. Listen for “på balkongen” and watch where each one puts the line break.

## Choosing a preset

Use **Podcast** for full sentences in Swedish or **Reels** for one to three words at a time. Both use [KB-Whisper](https://huggingface.co/KBLab/kb-whisper-large). For other languages, **Auto** detects the language with Whisper large-v3. **Custom** lets you set the line length, case and punctuation.

On 100 recordings of people reading Swedish aloud, KB-Whisper made **25 word errors** and large-v3 made **101** across 1,030 reference words on Apple Silicon. [Reproduce the wording benchmark](benchmarks/README.md).

On 160 Swedish recordings where the transcript matched every word, **1,625 of 1,661 word starts** were within one frame at 25 fps of a second speech model's estimate. [See the timing test and its limits](benchmarks/README.md#word-starts-at-25-fps).

**Check timing before export.** In the [Reels example](https://delarc0.github.io/resolve-whisper/?preset=reels), “ANDRA PLANER” appears together for one second. Reels uses speech timing to choose breaks and keeps short words with their neighbours when possible. Reels and Podcast can move a break by up to 80 ms to give a short cue more reading time. Fast speech can still produce short cues.

## Install

Use 64-bit Python 3.11 through 3.14. We recommend 3.12 on both platforms.
Keep the cloned folder in place. Resolve runs the scripts from there.
For help from an AI assistant, see the [assisted install guide](AGENT_INSTALL.md).

### Mac (Apple Silicon)

Use macOS 14 or newer. The last [MLX](https://osv.dev/vulnerability/PYSEC-2025-138) and [PyTorch](https://osv.dev/vulnerability/PYSEC-2025-194) builds for macOS 13 have known security issues.

Run these commands in Terminal with Git and [Homebrew](https://brew.sh/) installed.

```sh
brew install python@3.12 python-tk@3.12 ffmpeg
git clone https://github.com/delarc0/resolve-whisper.git
cd resolve-whisper
PATH="$(brew --prefix python@3.12)/libexec/bin:$PATH" ./setup.sh
```

Setup prepares the configured model, Swedish by default. The first use of
Auto or another language downloads a second model. Allow about 3 GB per
model, plus 356 MB for Swedish timing and space for dependencies.

### Windows (10/11)

Install Git and [Python 3.12](https://www.python.org/downloads/windows/)
with **Add python.exe to PATH** selected. Run these commands in PowerShell.

```powershell
git clone https://github.com/delarc0/resolve-whisper.git
cd resolve-whisper
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

Windows setup prepares both Whisper models and the Swedish timing model (about 6.4 GB total). It
installs CUDA PyTorch when it detects an NVIDIA GPU. The Windows backend
also runs on CPU.

### Connect Resolve Studio

In **Preferences > System > General**, set **External scripting using** to
**Local**. Save and restart Resolve. Open a project and timeline, then run
**Workspace > Scripts > LAB37 Check**.

### Try a file without Resolve

After setup, run the command for your platform in the repository folder.
It creates `swedish.srt` next to the example audio, or a numbered copy
if you ran it before.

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

<details>
<summary>See the Custom settings and progress windows on Mac</summary>
<br>
<img src="docs/settings.png" alt="Swedish, 42 characters per line and all caps selected in Custom" width="390" align="top">
<img src="docs/progress.png" alt="Transcription progress and Cancel button" width="380" align="top">
</details>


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
never re-imports a stale cached version. New installs keep every file.
Upgrading preserves your settings. If you have an older install, check
`keep_srt_days` in `caption_config.json` and set it to `0` to keep old captions.

---

## Settings

After running once, a `caption_config.json` file appears in the install folder. Open it in any text editor to change:

| Setting | Default | What it does |
|---|---|---|
| `language` | `"sv"` | Transcription language. `null` = auto-detect. Note: presets pass their own language flag (Reels/Podcast force `sv`, Auto forces auto-detect), so this mainly applies to `--file` mode. |
| `min_word_probability` | `0.0` | Drop words below this Whisper confidence (0 = off). Try `0.3` on noisy footage if junk words appear. |
| `max_chars_per_line` | `42` | Characters per subtitle line |
| `max_lines` | `1` | Lines per subtitle block |
| `min_duration_s` | `1.0` | Target minimum in seconds, limited by the next cue |
| `max_duration_s` | `7.0` | Longest a subtitle stays on screen (seconds) |
| `max_words_per_caption` | `0` | `0` = fill lines normally. `1-5` = maximum words per cue. The whole cue appears at once |
| `keep_srt_days` | `0` | Set a positive number to delete timestamped SRTs older than this many days in the default Captions folder. Leave it at zero to keep all files. |
| `uppercase` | `true` | ALL CAPS caption text (Resolve has no caps transform) |
| `use_kb_whisper` | `true` | Use KB-Whisper for Swedish (see below). Set `false` to force stock large-v3 |
| `align_swedish` | `true` | Match Swedish words to the source recording. Set to `false` to skip the extra model and use Whisper times |
| `initial_prompt` | `null` | Context hint for Whisper, e.g. names/jargon in the video |
| `output_dir` | `null` | Where SRTs are saved. `null` = `~/Desktop/Captions` (Resolve mode) |
| `beam_size` | `10` | Windows only; the Mac backend decodes greedily |
| `gap_frames` | `2` | Preferred gap in frames. Reels uses pauses and allows adjacent cues in continuous speech |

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

### Swedish timing

With Swedish selected, [VoxRex](https://huggingface.co/KBLab/wav2vec2-large-voxrex-swedish/tree/ca70e31c06a2617bf7fe3b4fb5d387d2b19b2983) checks each word against the recording. After a pause it checks the first sound again. If you say a phrase twice, it looks for the take closest to the original word times. It leaves the transcript alone. Set the word limit to **1** in Custom to see the individual word starts.

The first run downloads a [356 MB timing model](https://github.com/delarc0/resolve-whisper/releases/download/v2026.12.29/voxrex-sv-int8.onnx) and checks its SHA-256 before loading it. If you update offline, an already cached, verified copy of the earlier model still works. If neither is available, the log says that Whisper timings were kept. Auto and other languages skip this step. [See the timing tests](benchmarks/README.md#word-starts-at-25-fps).

Reels avoids breaks that would leave less than a quarter second to read a cue. If the words cannot fit together, it can move a boundary by up to 80 ms. A one-word limit keeps the word starts. Review rapid exchanges and names in the timeline before export.

### Where captions land

Captions are placed at the **in-point** you set, not at the top of the
timeline. If you render an in/out range, the tool shifts the subtitles to
match. If it can't determine the range with confidence, it places from the
timeline start rather than risk shifting them wrongly.

---

## Updating

**Mac upgrades require macOS 14 or newer.** On macOS 13 or earlier, keep your
current installation and skip the commands below. Older updaters can change
files before setup checks the macOS version.

```
./update.sh          # Mac
.\update.ps1         # Windows
```

The updater fetches the latest code, upgrades compatible dependencies and
copies the menu entries into Resolve. It tests audio decoding and speech
detection with the bundled recording before replacing the menu entries.
If the old Python environment is incompatible, setup saves it under
`.venv.previous.<timestamp>` and creates a new one.

Local edits are stashed, not discarded (`git stash pop` to get them back).
Restart Resolve afterwards, then run **LAB37 Check**.

To see which build you are on, run LAB37 Check, or look at the first line of
the run log: `resolve-whisper build <sha> (<date>)`. The log is
`~/Library/Logs/resolve_whisper.log` on Mac and `%TEMP%\resolve_whisper.log` on
Windows.

---

## Health check

Run this once after install and after any DaVinci Resolve update:

**From Resolve:** Workspace > Scripts > **LAB37 Check**
**Or terminal:** `./.venv/bin/python caption.py --check`

Check decodes the sample, detects speech, checks the output folder and
connects to Resolve. It also checks the `Audio Only` render preset and
creates it if missing. The report is `~/Library/Logs/resolve_whisper_check.log`
on Mac and `%TEMP%\resolve_whisper_check.log` on Windows.

**Save custom export settings as a preset first.** Both Check and timeline
captioning use the Deliver page. They restore the format, codec, mode,
destination and export settings that Resolve reports. The API can omit
unsaved settings such as quality or the custom filename. Check Deliver
before your next export.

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
Select a timeline and run **LAB37 Check**. If the run log never starts on
Mac, check `~/Library/Logs/resolve_whisper_launch.log` for startup errors.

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
Run **LAB37 Check**. Resolve 21 supplies a factory preset. On older
versions, save your custom settings first. To replace a broken preset,
run `./.venv/bin/python create_audio_only_preset.py --force` on Mac or
`.\.venv\Scripts\python.exe create_audio_only_preset.py --force` on Windows.

**Render starts but never completes / log shows "Render timed out"**
Check the run log and the queue on the Deliver page. Wait for any other render to finish, then try again.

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

File mode defaults to Swedish on a fresh install. If `video.srt` exists,
the next run writes `video (2).srt`. An explicit `--output` replaces
the chosen SRT.

## Requirements

- DaVinci Resolve Studio 18+ for the timeline workflow. File mode runs independently.
- Python 3.11 through 3.14 (64-bit)
- Mac (Apple Silicon, macOS 14+, MLX backend) or Windows 10/11 (faster-whisper backend;
  NVIDIA GPU used automatically via CUDA, else CPU)
- About 3 GB per Whisper model, 356 MB for Swedish timing, plus Python dependencies and optional CUDA libraries

## Support

If Resolve Whisper saves you time on an edit, a GitHub star helps other
editors find it. For [bug reports](https://github.com/delarc0/resolve-whisper/issues),
include your Resolve version and the relevant lines from LAB37 Check.
Remove project names and personal paths before posting.

[Contributing](CONTRIBUTING.md) covers testing and pull requests.

## License

MIT - see [LICENSE](LICENSE). The Whisper models and DaVinci Resolve
itself carry their own separate licenses. The example audio and transcripts
are [attributed separately](benchmarks/README.md).

[LAB37](https://lab37.io/) · [Latest release](https://github.com/delarc0/resolve-whisper/releases/latest) · [Test runs](https://github.com/delarc0/resolve-whisper/actions/workflows/tests.yml)
