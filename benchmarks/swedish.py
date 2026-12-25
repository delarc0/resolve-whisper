"""Measure word errors in Swedish SRT output. See benchmarks/README.md."""
import re
import sys
import tempfile
from pathlib import Path

import mlx.core as mx
import pyarrow.parquet as pq
from rapidfuzz.distance import Levenshtein

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import config
from srt import words_to_captions, words_to_srt
from transcribe import Transcriber


def words(text):
    return re.findall(r"[^\W_]+", text.casefold())


def measure(rows, use_kb):
    config.cfg.update(config.DEFAULT_CONFIG, use_kb_whisper=use_kb)
    mx.random.seed(0)
    engine = Transcriber()
    if use_kb and config.KB_WHISPER_MLX_REVISION not in engine.model_name:
        raise RuntimeError("Expected the pinned MLX snapshot. Check for a local conversion or fallback.")
    if engine._vad is None:
        raise RuntimeError("Silero VAD failed to load.")
    errors = total = exact = 0
    durations = []
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "sample.flac"
        for row in rows:
            path.write_bytes(row["audio"]["bytes"])
            segments = engine.transcribe(str(path))
            config.cfg.update(max_words_per_caption=0, max_chars_per_line=42)
            srt = words_to_srt(segments)
            if use_kb:
                config.cfg.update(max_words_per_caption=3, max_chars_per_line=22)
                for cue in words_to_captions(segments, fps=24):
                    durations.append(round(cue["end"] * 1000) - round(cue["start"] * 1000))
            body = " ".join(line for cue in srt.strip().split("\n\n")
                            for line in cue.splitlines()[2:])
            reference = words(row["text"])
            distance = Levenshtein.distance(reference, words(body))
            errors += distance
            total += len(reference)
            exact += distance == 0
    name = "KB-Whisper" if use_kb else "large-v3"
    print(f"{name}   {errors}/{total} errors ({errors / total:.2%} WER), "
          f"{exact}/{len(rows)} exact matches", flush=True)
    if durations:
        print(f"Reels at 24 fps: {sum(t < 250 for t in durations)} of {len(durations)} cues "
              f"below 250 ms, shortest {min(durations)} ms")


if __name__ == "__main__":
    data = pq.ParquetFile(sys.argv[1])
    rows = next(data.iter_batches(batch_size=100)).to_pylist()
    print(f"{len(rows)} clips, {len({r['speaker'] for r in rows})} speaker IDs, "
          f"{sum(r['duration'] for r in rows):.1f} seconds", flush=True)
    for use_kb in (False, True):
        measure(rows, use_kb)
