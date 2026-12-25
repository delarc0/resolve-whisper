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

## Run it on Apple Silicon

From the repository root after [Mac setup](../README.md#mac-apple-silicon),
run the following commands. The data download is about 124 MB. Each model
uses about 3 GB. The extra packages are only needed for this comparison.

```sh
.venv/bin/python -m pip install --upgrade pyarrow rapidfuzz
curl -fL 'https://huggingface.co/datasets/KlangAI/klang-dialects/resolve/4117db6f1c53f5c1ca03309ce2a8060b96653708/data/sv/clean/test-00000-of-00002.parquet' -o /tmp/klang-sv-clean.parquet
.venv/bin/python benchmarks/swedish.py /tmp/klang-sv-clean.parquet
```

The script uses default settings in memory and leaves your config file
alone. It stops if the Swedish run falls back to stock Whisper or loads a
local conversion. Decoder retries and library versions can affect the count.

Dataset and [example recording](../examples/swedish.flac) by Klang, 2026,
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The example is
the original FLAC from row 0, ID `8700432d9291_0`. Resolve Whisper generated
the two example SRT files from it. The sample and its transcripts are
attributed under the same license.

## Check the [listening demo](https://delarc0.github.io/resolve-whisper/)

The player uses the first 3.84 seconds of the example FLAC, converted to
mono PCM WAV, and the two exported SRT files. The share video plays that
excerpt twice. The short Reels cues are unchanged. The audio and transcript
excerpts retain the Klang attribution and CC BY 4.0 license above.

Run `python benchmarks/demo.py --check` from the repository root with
NumPy and soundfile installed. Omit `--check` to rebuild the WAV, waveform
and caption data after changing the example. Regenerate the illustration
and video separately if the recording or cuts change.
