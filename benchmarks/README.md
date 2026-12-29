# Swedish subtitle benchmark

The script compares the words in the finished SRT with the reference for
each recording. Both models run through the same file decoder, speech
detector, word cleanup and Podcast caption settings.

| Model on Apple Silicon | Word errors | Word error rate | Clips with every word correct |
| --- | ---: | ---: | ---: |
| Whisper large-v3 | 101 | 9.81% | 56/100 |
| KB-Whisper large | 25 | 2.43% | 86/100 |

One run on an Apple M5 Max, Python 3.12.16, mlx-whisper 0.4.3, MLX 0.33.0
and silero-vad 6.3. The models were
[large-v3](https://huggingface.co/mlx-community/whisper-large-v3-mlx/tree/49e6aa286ad60c14352c404340ded53710378a11)
and [Tibber's MLX conversion of KB-Whisper](https://huggingface.co/Tibber-se/kb-whisper-large-mlx/tree/d960479e1e3f43bd8470a7856ac40808e29d1f06).

## What the numbers cover

We used the first 100 rows in the first test shard of
[Klang Dialects](https://huggingface.co/datasets/KlangAI/klang-dialects/tree/4117db6f1c53f5c1ca03309ce2a8060b96653708),
`sv-clean`. That sample has 40 speaker IDs, 960.4 seconds of audio and
1,030 reference words. People read prompts, some of which repeat. Results
on interviews, overlapping voices or background music may differ.

The script removes SRT indices and timestamps, folds case and splits on
punctuation and whitespace. It sums word substitutions, insertions and
deletions across clips and divides by the total reference word count.
Numbers stay as written. The score covers wording only. It doesn't measure
caption timing, punctuation or line breaks.

## Caption timing

In row 91 of that sample, the
[December 25 release](https://github.com/delarc0/resolve-whisper/releases/tag/v2026.12.25)
displayed “Vi” at 0.760 s, during a pause. The current Reels cue “Vi satt ute”
starts at 1.700 s. A second speech model put “Vi” at 1.720 s.

### Word starts at 25 fps

We compared the [previous timing code](https://github.com/delarc0/resolve-whisper/commit/7f6475a05802323df9df6bf5b8639805933a64eb)
and its 317 MB model with the new alignment and 356 MB model. All three passes
received the same KB-Whisper words, timestamps and original mono audio.
One frame is 40 ms.

| Timing pass | Within 40 ms | Over 100 ms early | Over 100 ms late | Median absolute difference | 90th percentile |
| --- | ---: | ---: | ---: | ---: | ---: |
| Previous code and model | 1,574 / 1,661 | 48 | 3 | 12 ms | 32 ms |
| Previous code, new model | 1,607 / 1,661 | 16 | 4 | 12 ms | 28 ms |
| New code and model | 1,625 / 1,661 | 4 | 2 | 12 ms | 28 ms |

The reference is [MMS_FA](https://docs.pytorch.org/audio/stable/generated/torchaudio.pipelines.MMS_FA.html),
a second automatic aligner. It gives a useful cross-check, with no human
judgement of when a subtitle feels right. Only recordings whose entire
normalized transcript matched the reference count toward word timing.
Early and late mean strictly more than 100 ms before or after MMS_FA.

The first 100 clips are the wording sample above. We then walked the same
shard in order, skipping any speaker or normalized prompt already seen in
the selected clips, until we had 100 more. We used both sets for development.
The [reference file](word-starts.json) lists the zero-based row index and
word starts in milliseconds.

Of 200 recordings, 160 had an exact transcript. On the first 100 clips,
853 of 871 measured words landed within one frame. On the second 100,
772 of 790 did. Across all 200 recordings, none of 1,087 Reels captions
lasted less than 250 ms.

We also checked a 10-minute, 20-second interview. Of 1,880 recognized
words, 1,451 started within 40 ms of the second model's estimate, up from
1,252. Here both aligners used the recognized text, which can contain
errors. Three of 831 Reels captions and none of 341 Podcast captions
lasted less than 250 ms. Check fast exchanges before delivery. This private
recording is excluded from the public benchmark.

As a separate check, we joined two copies of the 6.48-second example
recording with 12 seconds of silence. Both sets of 11 words survived.
Reels displayed “Ska du med” at 0.724 s and again at 19.200 s.

### Timing model

The [release asset](https://github.com/delarc0/resolve-whisper/releases/download/v2026.12.29/voxrex-sv-int8.onnx)
comes from [KBLab's Swedish VoxRex model](https://huggingface.co/KBLab/wav2vec2-large-voxrex-swedish/tree/ca70e31c06a2617bf7fe3b4fb5d387d2b19b2983)
([CC0](https://creativecommons.org/publicdomain/zero/1.0/)). The ONNX export uses
opset 17 with dynamic sequence length and per-channel signed int8 quantization
for MatMul weights. The file is 356,173,219 bytes. Its SHA-256 is
`2c6f3a03b14e126fdeaf097dfdab850ef934601fc5720c30fc1a8d6f5735dd9d`.

## Run it on Apple Silicon

From the repository root after [Mac setup](../README.md#mac-apple-silicon),
run the following commands. The data download is about 124 MB. Each model
uses about 3 GB. Swedish timing uses one additional 356 MB download.
The extra packages are only needed for this comparison.

```sh
.venv/bin/python -m pip install --upgrade pyarrow rapidfuzz
curl -fL 'https://huggingface.co/datasets/KlangAI/klang-dialects/resolve/4117db6f1c53f5c1ca03309ce2a8060b96653708/data/sv/clean/test-00000-of-00002.parquet' -o /tmp/klang-sv-clean.parquet
.venv/bin/python benchmarks/swedish.py /tmp/klang-sv-clean.parquet
```

The script uses default settings in memory and leaves your config file
alone. It stops if the Swedish run falls back to stock Whisper or loads a
local conversion. Decoder retries and library versions can affect the count.

For the timing comparison, use the same shard and environment. The script
prints the first 100 clips, the second 100, then the combined result.

```sh
.venv/bin/python benchmarks/timing.py /tmp/klang-sv-clean.parquet
```

To regenerate the reference separately, use an environment with PyTorch,
torchaudio, PyArrow, NumPy and soundfile. This downloads MMS_FA on first use.
The command writes a new file and leaves the published estimates alone.

```sh
python benchmarks/timing.py /tmp/klang-sv-clean.parquet --make-reference /tmp/word-starts.json
```

Dataset and [example recording](../examples/swedish.flac) by Klang, 2026,
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The example is
the original FLAC from row 0, ID `8700432d9291_0`. Resolve Whisper generated
the two example SRT files from it. The sample and its transcripts are
attributed under the same license.

## Check the [listening demo](https://delarc0.github.io/resolve-whisper/)

The player uses the first 3.84 seconds of the example FLAC, converted to
mono PCM WAV, and the two exported SRT files. The share video plays that
excerpt twice with the exact cue boundaries from the example SRTs. The audio and transcript
excerpts retain the Klang attribution and CC BY 4.0 license above.

Run `python benchmarks/demo.py --check` from the repository root with
NumPy and soundfile installed. Omit `--check` to rebuild the WAV, waveform
and caption data after changing the example. Regenerate the illustration
and video separately if the recording or cuts change.
