"""Measure Swedish word starts against a second aligner. See README.md."""
import argparse
import io
import json
from pathlib import Path
import re
import sys
import unicodedata

import numpy as np
import soundfile as sf

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

REFERENCE = Path(__file__).with_name("word-starts.json")


def tokens(text):
    return re.findall(r"[^\W_]+", text.casefold())


def sample(data):
    """First 100 rows, then 100 new speakers reading distinct new prompts."""
    prompts, speakers = set(), set()
    for i, row in enumerate(data):
        prompt = tuple(tokens(row["text"]))
        if i >= 100 and (prompt in prompts or row["speaker"] in speakers):
            continue
        yield i, row
        prompts.add(prompt)
        speakers.add(row["speaker"])


def audio(row):
    x, rate = sf.read(io.BytesIO(row["audio"]["bytes"]), dtype="float32")
    if rate != 16000 or x.ndim != 1:
        raise ValueError("Expected 16 kHz mono audio")
    return x


def reference(rows):
    import torch
    from torchaudio.functional import forced_align, merge_tokens
    from torchaudio.pipelines import MMS_FA

    torch.set_num_threads(5)
    model = MMS_FA.get_model(with_star=True).eval()
    vocab = MMS_FA.get_dict()
    with torch.inference_mode():
        for i, row in rows:
            words = [re.sub("[^a-z]", "", unicodedata.normalize("NFKD", t))
                     for t in tokens(row["text"])]
            if not all(words):
                yield [i, None]
                continue
            scores, _ = model(torch.from_numpy(audio(row))[None, :])
            ids = torch.tensor([[vocab[c] for w in words for c in w]], dtype=torch.int32)
            labels, probs = forced_align(scores, ids, blank=0)
            spans = merge_tokens(labels[0], probs[0].exp())
            if len(spans) != ids.shape[1]:
                raise ValueError(f"Incomplete alignment in row {i}")
            positions = np.cumsum([0] + [len(w) for w in words[:-1]])
            yield [i, [int(spans[k].start) * 20 for k in positions]]


def measure(rows, starts):
    import tempfile
    import mlx.core as mx
    import alignment
    import config
    from srt import words_to_captions
    from transcribe import Transcriber

    config.cfg.update(config.DEFAULT_CONFIG, language="sv", align_swedish=False)
    engine = Transcriber()
    if config.KB_WHISPER_MLX_REVISION not in engine.model_name or engine._vad is None:
        raise RuntimeError("Expected pinned KB-Whisper and Silero VAD")
    print("Timing model", Path(alignment.prepare_model()).name)
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "clip.flac"
        for n, ((i, row), (idx, ms)) in enumerate(zip(rows, starts, strict=True)):
            if i != idx:
                raise ValueError("Check dataset revision and shard")
            if n % 100 == 0:
                mx.random.seed(0)
            path.write_bytes(row["audio"]["bytes"])
            segments = engine.transcribe(str(path))
            # Fail loudly if alignment fails. Both revisions use the same
            # original mono samples and unaligned decoder word times.
            alignment.align_swedish(segments, audio(row))
            words = [w for s in segments for w in s.words]
            config.cfg.update(max_words_per_caption=3, max_chars_per_line=22)
            cues = words_to_captions(segments, fps=25)
            durations = [round(1000 * c["end"]) - round(1000 * c["start"]) for c in cues]
            spoken = [t for w in words for t in tokens(w.text)]
            if ms is None or spoken != tokens(row["text"]):
                yield durations, []
                continue
            actual = [round(1000 * w.start) for w in words for _ in tokens(w.text)]
            yield durations, [a - b for a, b in zip(actual, ms, strict=True)]


def report(results):
    durations = [d for ds, _ in results for d in ds]
    offsets = np.array([dt for _, delta in results for dt in delta])
    errors = np.abs(offsets)
    if not len(errors):
        raise ValueError("No clips matched the reference")
    print(f"{sum(bool(delta) for _, delta in results)}/{len(results)} exact transcripts, "
          f"{len(errors)} word starts, {sum(errors <= 40)} within 40 ms, "
          f"{sum(offsets < -100)} over 100 ms early, {sum(offsets > 100)} over 100 ms late")
    print(f"Median absolute difference {np.median(errors):g} ms, "
          f"90th percentile {np.percentile(errors, 90):g} ms, "
          f"{sum(t < 250 for t in durations)}/{len(durations)} Reels cues under 250 ms")


if __name__ == "__main__":
    from itertools import islice
    import pyarrow.parquet as pq

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("shard", type=Path)
    parser.add_argument("--make-reference", type=Path, help="Write MMS_FA starts to a new JSON file")
    args = parser.parse_args()
    clips = list(islice(sample(pq.read_table(args.shard).to_pylist()), 200))
    if len(clips) != 200:
        parser.error("Expected 200 recordings")
    if args.make_reference:
        with args.make_reference.open("x", encoding="utf-8") as file:
            file.write("[\n" + ",\n".join(json.dumps(r) for r in reference(clips)) + "\n]\n")
    else:
        results = list(measure(clips, json.loads(REFERENCE.read_text(encoding="utf-8"))))
        report(results[:100])
        report(results[100:])
        report(results)
