# The same nine seconds in Resolve Studio and Resolve Whisper

[Watch with sound](https://delarc0.github.io/resolve-whisper/compare.mp4) · [Download the audio](stockholm.flac?raw=true) · [Resolve Studio SRT](resolve.srt) · [Resolve Whisper SRT](whisper.srt)

Listen for the pause after “andra planer?”. Both tracks bring the second
speaker in on frame 125, exactly five seconds into the video. Resolve shows
“Vi satt ute på” together. Resolve Whisper moves “på” to the next caption,
so it appears with “balkongen”.

## How we made it

We used one 225-frame movie with a 25 fps timeline, the same mono audio,
Swedish, a single line, a 22-character limit and a two-frame gap setting.
The video shows both exports in the same font. The bars above and below
the waveform show when each caption is on screen.

- **A** uses Create Subtitles from Audio in DaVinci Resolve Studio 21.2.2
  with the default subtitle preset. We read the six captions and their
  start and end frames from the subtitle track and wrote them to SRT.
- **B** uses KB-Whisper and VoxRex on Apple Silicon. We used the three-word
  limit from Reels and kept punctuation. The SRT contains eight cues with
  millisecond times, rounded to the nearest frame for the comparison.

We kept each tool's spelling, capitalization and breaks. The two-frame gap
is a preference in Resolve Whisper. During continuous speech it allows
consecutive captions. This short example shows what the settings do.
For a larger sample, see the [timing benchmark](../../benchmarks/README.md).

To try the same audio after [setup](../../README.md#install), run this
from the repository root on Mac.

```sh
.venv/bin/python caption.py --no-ui --file examples/comparison/stockholm.flac --language sv --fps 25 --max-words 3 --max-chars 22 --max-lines 1
```

The audio and transcribed excerpts are from
[Klang Dialects](https://huggingface.co/datasets/KlangAI/klang-dialects/tree/4117db6f1c53f5c1ca03309ce2a8060b96653708)
by Klang, 2026, [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).
We joined 0.00 to 4.00 s of row 0 and 0.72 to 5.72 s of row 91 in the
first Swedish clean test shard. The FLAC contains the same 144,000 samples
as the movie used for transcription. The Stockholm illustration and
animation were made for this comparison.
